#!/usr/bin/env python3
"""
bonus_server.py — Serveur local Pipeline CM
Lance avec : python3 bonus_server.py
Écoute sur  : http://localhost:5001

PRÉREQUIS : Chrome doit tourner avec --remote-debugging-port=9222
Le script Lancer_Bonus_Server.command gère ça automatiquement.
"""

from flask import Flask, request, jsonify
from flask_cors import CORS
from playwright.sync_api import sync_playwright
from datetime import datetime, timedelta
import tempfile, os, threading, time, uuid, csv, io, re

app = Flask(__name__)
CORS(app, origins=["*"])

tasks = {}

BACKOFFICE_URL = "https://backoffice.meridianbet.com/#/login"
CDP_URL = "http://localhost:9222"
SINGLE_BONUS_URL = "https://backoffice.meridianbet.com/#/app/bonus-manager/single-bonus-notification"

# ── Nettoyage mémoire ────────────────────────────────────────────────────────
# tasks / sequences / single_bonus_auto_jobs grossissaient indéfiniment tant que
# le serveur restait lancé (aucune entrée n'était jamais supprimée, même une fois
# la tâche terminée) — observé par Abel comme un ralentissement progressif de la
# machine quand le serveur reste ouvert "à longueur de journée" sans redémarrer.
# _cleanup_old() purge les entrées terminées (marquées via `done_key`) au-delà de
# TASK_MAX_AGE, et plafonne chaque dict à TASK_MAX_COUNT en coupant d'abord les
# plus anciennes terminées — appelé à chaque création de tâche, donc aucun thread
# supplémentaire n'est nécessaire.
TASK_MAX_AGE = 3 * 3600   # 3h : une tâche terminée depuis plus longtemps est purgée
TASK_MAX_COUNT = 300      # garde-fou si l'horloge dérape ou si le volume explose

def _cleanup_old(d, done_key="done", max_age=TASK_MAX_AGE, max_count=TASK_MAX_COUNT):
    now = time.time()
    to_delete = [k for k, v in d.items()
                 if v.get(done_key) and (now - v.get("created_at", now) > max_age)]
    for k in to_delete:
        del d[k]
    if len(d) > max_count:
        done_sorted = sorted(
            (k for k, v in d.items() if v.get(done_key)),
            key=lambda k: d[k].get("created_at", 0)
        )
        for k in done_sorted[: len(d) - max_count]:
            del d[k]

def log(task_id, msg, level="info"):
    ts = datetime.now().strftime("%H:%M:%S")
    entry = {"ts": ts, "msg": msg, "level": level}
    tasks[task_id]["logs"].append(entry)
    print(f"[{ts}] [{level.upper()}] {msg}")

def make_task():
    _cleanup_old(tasks)
    tid = str(uuid.uuid4())[:8]
    tasks[tid] = {"status": "running", "logs": [], "errors": [], "done": False,
                  "rejected": [], "created_at": time.time()}
    return tid

# ── Comptes refusés en Bulk ──────────────────────────────────────────────────
# Le backoffice affiche PLUSIEURS messages différents dans le popup "PROBLEM WHILE
# TRYING TO CREATE NOTIFICATION" selon la raison du rejet — chacun se termine par
# l'Account ID du compte concerné. Ajouter un nouveau motif ici si un message encore
# différent apparaît un jour (ne pas tout miser sur un seul texte fixe).
REJECT_PATTERN = re.compile(r'undesirable user types?\s*(\d+)', re.IGNORECASE)
INACTIVE_PATTERN = re.compile(r'bonus account is not active\s*(\d+)', re.IGNORECASE)
REJECT_PATTERNS = (REJECT_PATTERN, INACTIVE_PATTERN)

def extract_rejected_account_id(text):
    """Cherche l'Account ID dans le texte d'un popup de rejet, en essayant chaque
    motif connu (REJECT_PATTERNS) tour à tour. Retourne None si aucun ne correspond
    plutôt que de deviner un numéro au hasard dans le texte."""
    for pat in REJECT_PATTERNS:
        m = pat.search(text)
        if m:
            return m.group(1)
    return None

def parse_account_amounts(csv_content):
    """{account_id: montant} depuis le CSV du bulk (colonnes Account ID / Bonus Amount,
    souple sur les noms de colonnes — et CSV SANS en-tête : account_id,amount,... comme
    les fichiers Sport_Daily_*.csv générés par le Pipeline)."""
    amounts = {}
    try:
        reader = csv.DictReader(io.StringIO(csv_content))
        fieldnames = reader.fieldnames or []
        acc_col = next((c for c in fieldnames if 'account' in c.lower()), None)
        amt_col = next((c for c in fieldnames
                        if 'amount' in c.lower() or 'montant' in c.lower()), None)
        if acc_col:
            for row in reader:
                acc = (row.get(acc_col) or '').strip()
                if not acc:
                    continue
                amounts[acc] = (row.get(amt_col) or '').strip() if amt_col else ''
            return amounts
        # Pas d'en-tête reconnaissable → fichier brut "account_id,amount[,...]" sans en-tête
        for row in csv.reader(io.StringIO(csv_content)):
            if not row or not row[0].strip():
                continue
            acc = row[0].strip()
            amounts[acc] = row[1].strip() if len(row) > 1 else ''
    except Exception:
        pass
    return amounts

def wait_for_route(page, task_id, url_fragment, marker_selector, timeout=20000, poll=0.3):
    """
    Attend que l'URL contienne url_fragment ET qu'un élément marker_selector soit
    visible. Nécessaire car le routing Angular par hash (#/...) ne redéclenche pas
    toujours un évènement 'load'/'domcontentloaded' détectable : sans ce double
    contrôle on risque d'agir sur le contenu de l'ANCIENNE route encore affichée
    pendant la transition (ex: bouton Browse de la page précédente).
    """
    deadline = time.time() + timeout / 1000
    last_err = None
    while time.time() < deadline:
        if url_fragment in page.url:
            try:
                page.wait_for_selector(marker_selector, timeout=1500, state="visible")
                return True
            except Exception as e:
                last_err = e
        time.sleep(poll)
    raise Exception(f"Route '{url_fragment}' non atteinte après {timeout}ms "
                     f"(url actuelle : {page.url}) — {last_err}")

def fill_currency_dates_template(page, task_id, template=None, days=6, is_bulk=True):
    """Remplit Currency (XAF) + Dates (Acceptance/Expiration, J+<days>) + Bonus
    Notification Template. Currency et Dates sont IDENTIQUES entre Bulk et Single
    Bonus (jamais cassées, aucune raison de les séparer) et restent partagées.

    Le champ Template, en revanche, NE PEUT PAS utiliser un seul et même sélecteur
    pour les deux formulaires : Bulk et Single Bonus sont deux composants Angular
    différents malgré une apparence visuelle identique. Preuve directe (vidéo
    d'Abel) : Bulk utilise du vrai Material (mat-select fonctionne pour Currency),
    donc son champ Template passe très probablement par un vrai <mat-label>, tandis
    que le diagnostic sur Single Bonus avait révélé un <label> HTML brut sans AUCUN
    mat-form-field/mat-label. Une tentative de sélecteur unique "label, mat-label"
    a quand même échoué sur Bulk (toujours vide) sans qu'on sache exactement
    pourquoi — plutôt que de continuer à deviner sur un sélecteur partagé, on
    restaure le sélecteur ORIGINAL prouvé pour Bulk (celui qui fonctionnait avant
    toute cette saga) et on garde la logique par label dédiée à Single Bonus,
    chacune dans sa branche isolée via `is_bulk`."""
    # Currency = XAF — ce formulaire n'a jamais de <select> natif (toujours du
    # mat-select), donc le repli ci-dessous ne sert qu'en tout dernier recours. Sans
    # timeout explicite, Playwright attend 30s par défaut avant d'abandonner — vu en
    # vrai sur un compte où le clic mat-select primaire a échoué juste après le
    # redémarrage du serveur (page pas encore tout à fait stabilisée) : 41s perdues
    # sur ce seul compte. Timeout court ici pour échouer vite plutôt que de bloquer
    # toute la file d'automatisation sur un repli qui n'aboutit quasiment jamais.
    log(task_id, "Currency = XAF...")
    try:
        page.locator("mat-select").first.click(timeout=10000)
        time.sleep(0.2)
        page.locator("mat-option:has-text('XAF')").click(timeout=10000)
    except Exception:
        try:
            page.locator("select").first.select_option(label="XAF", timeout=3000)
        except Exception as e:
            log(task_id, f"Currency : {e}", "warn")
    time.sleep(0.2)

    # Dates J+<days> — via calendrier custom (clic sur le jour), Acceptance puis Expiration
    target_date  = datetime.now() + timedelta(days=days)
    target_day   = str(target_date.day)
    target_month = target_date.month
    target_str   = target_date.strftime("%d/%m/%Y 00:00:00")
    log(task_id, f"Dates J+{days} : {target_str} (jour={target_day})")

    def pick_date_from_calendar(field_index):
        try:
            cal_icons = page.locator(".calendar-icon, mat-icon.calendar-icon, "
                                    "meridian-date-time-input mat-icon")
            n_icons = cal_icons.count()
            log(task_id, f"  {n_icons} icônes calendrier trouvées")
            cal_icons.nth(field_index).click()
            time.sleep(0.8)

            months_en = ['JAN','FEB','MAR','APR','MAY','JUN',
                         'JUL','AUG','SEP','OCT','NOV','DEC']
            for _ in range(3):
                try:
                    header = page.locator(".mat-calendar-period-button, "
                                          "[class*='period-button'], "
                                          ".mat-calendar-body-label").first.inner_text(timeout=2000)
                    current_month = None
                    for mi, mn in enumerate(months_en, 1):
                        if mn in header.upper():
                            current_month = mi
                            break
                    if current_month and current_month < target_month:
                        log(task_id, f"  → Navigation mois suivant ({header})")
                        page.locator("button[aria-label='Next month'], "
                                    ".mat-calendar-next-button").click()
                        time.sleep(0.5)
                    else:
                        break
                except Exception:
                    break

            day_cells = page.locator(".mat-calendar-body-cell-content")
            n_cells = day_cells.count()
            log(task_id, f"  {n_cells} cellules — cible jour {target_day}")
            clicked = False
            for ci in range(n_cells):
                try:
                    txt = day_cells.nth(ci).inner_text(timeout=300).strip()
                    if txt == target_day:
                        day_cells.nth(ci).click()
                        clicked = True
                        log(task_id, f"  ✅ {target_day}/{target_month:02d} sélectionné")
                        break
                except Exception:
                    pass
            if not clicked:
                log(task_id, f"  ⚠️ Jour {target_day} non trouvé", "warn")
            time.sleep(0.3)
            page.keyboard.press("Escape")
            time.sleep(0.2)
        except Exception as e:
            log(task_id, f"  Calendrier champ {field_index} : {e}", "warn")
            page.keyboard.press("Escape")

    log(task_id, "Calendrier Acceptance Date...")
    pick_date_from_calendar(0)
    log(task_id, "Calendrier Expiration Date...")
    pick_date_from_calendar(1)
    time.sleep(0.2)

    if not template:
        log(task_id, "ℹ️ Pas de template connu pour ce type de bonus — "
                     "complète Template/Territory/Conditions manuellement", "warn")
        return
    log(task_id, f"Template: {template}...")

    if is_bulk:
        # BULK — sélecteur ORIGINAL, celui qui fonctionnait avant toute cette saga de
        # debug (restauré tel quel suite au retour d'Abel : le sélecteur "label,
        # mat-label" cassait Bulk). Ne plus toucher sans un retour explicite d'Abel
        # confirmant que CE sélecteur précis a cessé de marcher.
        try:
            tmpl = page.locator("label:has-text('Bonus Notification Template') + div input, "
                               "mat-label:has-text('Bonus Notification Template') ~ input, "
                               "input[formcontrolname*='template'], "
                               "input[formcontrolname*='Template']").first
            if tmpl.count() == 0:
                all_text = page.locator("input[type='text']:not([disabled])")
                n = all_text.count()
                log(task_id, f"  {n} inputs text actifs — cible le 3ème")
                tmpl = all_text.nth(2)
            tmpl.click()
            tmpl.fill(template)
            time.sleep(0.8)
            page.locator(f"mat-option:has-text('{template}')").first.click(timeout=15000)
            time.sleep(0.15)
            log(task_id, "Template selectionne - Territory + Conditions auto-remplis")
        except Exception as e:
            log(task_id, f"Template : {e}", "warn")
        return

    # SINGLE BONUS — le diagnostic `🔍 DEBUG champs détectés` (partagé par Abel) a
    # prouvé que le texte "Bonus Notification Template" n'est DANS AUCUN <label> ni
    # <mat-label> sur cette page (tous vides ou absents) : le ciblage par texte de
    # label était voué à l'échec depuis le début sur ce formulaire précis, quelle que
    # soit la variante essayée. Le même diagnostic, répété sur 4 comptes réels,
    # montre en revanche un repère structurel CONSTANT : le champ Template est
    # TOUJOURS le mat-form-field qui précède immédiatement le premier <textarea>
    # (Bonus Type Body Text) dans l'ordre du DOM — vrai sur les 4 tests malgré un
    # léger décalage d'index entre eux (un champ supplémentaire apparaît parfois
    # avant). On cible donc par cette position relative plutôt que par texte.
    try:
        handle = page.evaluate_handle("""
        () => {
            const fields = Array.from(document.querySelectorAll('mat-form-field'));
            for (let i = 0; i < fields.length; i++) {
                if (!fields[i].querySelector('textarea')) continue;
                for (let j = i - 1; j >= 0; j--) {
                    const inp = fields[j].querySelector('input, textarea');
                    if (inp) return inp;
                }
            }
            return null;
        }
        """)
        tmpl_el = handle.as_element()
        if tmpl_el is None:
            debug_fields = page.evaluate("""
            () => Array.from(document.querySelectorAll('mat-form-field')).map((f, i) => {
                const inputEl = f.querySelector('input, textarea');
                return { i, tag: inputEl ? inputEl.tagName : null, id: inputEl ? inputEl.id : null };
            })
            """)
            log(task_id, f"⚠️ Aucun <textarea> trouvé sur la page (repère Template "
                         f"introuvable) — champs détectés : {debug_fields}", "warn")
            return

        tmpl_el.click()
        tmpl_el.fill(template)
        time.sleep(0.8)

        overlay_options = page.locator(".cdk-overlay-container mat-option, [role='option']")
        try:
            overlay_options.first.wait_for(timeout=5000, state="visible")
        except Exception:
            pass
        n_opts = overlay_options.count()
        opt_texts = []
        for oi in range(min(n_opts, 10)):
            try:
                opt_texts.append(overlay_options.nth(oi).inner_text(timeout=500).strip())
            except Exception:
                pass
        log(task_id, f"🔍 DEBUG options Template proposées ({n_opts}) : {opt_texts}", "info")

        if n_opts == 0:
            log(task_id, "⚠️ Aucune option proposée par le dropdown Template — "
                         "vérifier le nom exact du template dans le backoffice", "warn")
        else:
            overlay_options.filter(has_text=template).first.click(timeout=15000)
            time.sleep(0.15)

        readback = ""
        try:
            readback = tmpl_el.input_value(timeout=1000).strip()
        except Exception:
            pass
        if readback:
            log(task_id, f"✅ Template rempli : '{readback}' - Territory + Conditions auto-remplis")
        else:
            log(task_id, "⚠️ Champ Template vide après sélection — vérifier manuellement", "warn")
    except Exception as e:
        log(task_id, f"Template : {e}", "warn")

def fill_single_bonus(page, task_id, account_id, amount, template=None):
    """Remplit le formulaire Single Bonus Notification pour un compte refusé du bulk.
    Ne clique JAMAIS Send ici — ça reste la responsabilité de l'appelant.

    Retourne (account_ok, amount_ok) : True seulement si la valeur RELUE dans le
    champ après remplissage correspond exactement à ce qu'on voulait y écrire.
    C'est le garde-fou qui permet un Send automatique sans risque de valider un
    formulaire mal rempli (mauvais sélecteur, champ pas encore chargé, etc.) —
    account_ok/amount_ok à False DOIT empêcher tout clic Send automatique en aval."""
    all_inputs = page.locator("input[type='text']:not([disabled]), input[type='number']:not([disabled])")

    # DIAGNOSTIC TEMPORAIRE — deux correctifs à l'aveugle (sélecteur CSS, puis
    # get_by_label) n'ont pas résolu la confusion Template/Header : on liste les
    # vrais champs du formulaire (label visible, formcontrolname, id, aria-labelledby)
    # dans les logs pour voir la structure réelle au lieu de deviner une 3e fois.
    try:
        debug_fields = page.evaluate("""
        () => Array.from(document.querySelectorAll('mat-form-field')).map((f, i) => {
            const labelEl = f.querySelector('mat-label');
            const inputEl = f.querySelector('input, textarea');
            return {
                i,
                label: labelEl ? labelEl.textContent.trim() : null,
                tag: inputEl ? inputEl.tagName : null,
                formcontrolname: inputEl ? inputEl.getAttribute('formcontrolname') : null,
                id: inputEl ? inputEl.id : null,
                ariaLabelledby: inputEl ? inputEl.getAttribute('aria-labelledby') : null,
            };
        })
        """)
        log(task_id, f"🔍 DEBUG champs détectés : {debug_fields}", "info")
    except Exception as e:
        log(task_id, f"DEBUG champs : {e}", "warn")

    account_ok = False
    try:
        acc_input = page.locator("label:has-text('Account ID') + div input, "
                                 "input[formcontrolname*='account' i]").first
        if acc_input.count() == 0:
            acc_input = all_inputs.nth(0)
        acc_input.click()
        acc_input.fill(str(account_id))
        readback = acc_input.input_value(timeout=2000).strip()
        account_ok = (readback == str(account_id).strip())
        if account_ok:
            log(task_id, f"✅ Account ID = {account_id}")
        else:
            log(task_id, f"⚠️ Account ID relu = '{readback}' ≠ '{account_id}' attendu — "
                         f"champ probablement mal ciblé", "warn")
    except Exception as e:
        log(task_id, f"Account ID : {e}", "warn")

    amount_ok = False
    if amount:
        try:
            amt_input = page.locator("label:has-text('Amount') + div input, "
                                     "input[formcontrolname*='amount' i]").first
            if amt_input.count() == 0:
                amt_input = all_inputs.nth(1)
            amt_input.click()
            amt_input.fill(str(amount))
            readback_amt = amt_input.input_value(timeout=2000).strip()
            amount_ok = (readback_amt == str(amount).strip())
            if amount_ok:
                log(task_id, f"✅ Amount = {amount}")
            else:
                log(task_id, f"⚠️ Amount relu = '{readback_amt}' ≠ '{amount}' attendu", "warn")
        except Exception as e:
            log(task_id, f"Amount : {e}", "warn")
    else:
        log(task_id, "ℹ️ Montant inconnu pour ce compte — à compléter manuellement", "warn")

    # Currency/Dates partagés avec Bulk (jamais cassés) ; Template utilise la branche
    # Single Bonus (is_bulk=False) dédiée à sa structure DOM propre.
    fill_currency_dates_template(page, task_id, template=template, days=6, is_bulk=False)

    return account_ok, amount_ok

def click_send_and_confirm(page, task_id, max_loops=25, grace_misses=3):
    """Clique Send sur le formulaire Single Bonus Notification puis avale les
    popups de confirmation qui suivent (Yes / Ok / OK / Confirm). Retourne True
    si au moins une confirmation a été cliquée (signe que l'envoi a bien
    démarré), False si rien n'a réagi (à vérifier manuellement).

    IMPORTANT : tant qu'aucune confirmation n'a encore été vue, on NE break
    JAMAIS sur une vérification vide isolée — le popup peut mettre plus d'un
    cycle (0.4s) à apparaître après le clic Send (aller-retour serveur), et
    casser dès la 1ère vérification vide transformait un simple retard
    d'affichage en faux échec "confirmation non détectée". On n'arrête tôt
    qu'APRÈS avoir vu au moins une confirmation, et seulement après
    `grace_misses` vérifications vides consécutives (plus aucun popup ne
    vient) — pour ne pas non plus attendre inutilement `max_loops` complet
    une fois la chaîne de popups terminée."""
    try:
        page.locator("button:has-text('Send')").last.click(timeout=15000)
    except Exception as e:
        log(task_id, f"❌ Bouton Send introuvable : {e}", "error")
        return False
    time.sleep(0.5)
    confirmed = False
    misses_since_confirm = 0
    for _ in range(max_loops):
        time.sleep(0.4)
        try:
            btn = page.locator("button:has-text('Yes'), button:has-text('Ok'), "
                               "button:has-text('OK'), button:has-text('Confirm')")
            if btn.count() > 0 and btn.first.is_visible():
                btn.first.click(timeout=5000)
                confirmed = True
                misses_since_confirm = 0
                continue
        except Exception:
            pass
        if confirmed:
            misses_since_confirm += 1
            if misses_since_confirm >= grace_misses:
                break
        # avant la 1ère confirmation : on continue de patienter jusqu'à max_loops

    if not confirmed:
        # Diagnostic : sans ça, "confirmation d'envoi non détectée" ne dit pas si
        # c'est un vrai bug ou un rejet normal du backoffice (compte inactif/
        # restreint, déjà vu plusieurs fois et jugé normal par Abel) — on capture
        # ce qui est réellement affiché au moment de l'échec pour trancher sans
        # deviner, au lieu de reposer sur un screenshot manuel après coup.
        try:
            if _reject_popup_present(page):
                log(task_id, "ℹ️ Popup de rejet backoffice détecté à cet instant "
                             "(ex: compte inactif/restreint) — probablement normal, "
                             "pas un bug : vérifie ce compte côté backoffice", "warn")
            else:
                body_text = page.locator("body").inner_text(timeout=2000)[:400]
                log(task_id, f"🔍 DEBUG état de la page à l'échec : {body_text}", "warn")
        except Exception as e:
            log(task_id, f"DEBUG diagnostic échec confirmation : {e}", "warn")

    return confirmed

def _reject_popup_present(page):
    """Détecte la présence du popup de rejet via son TITRE commun aux différents
    messages ('PROBLEM WHILE TRYING TO CREATE NOTIFICATION'), avec repli sur l'ancien
    texte 'undesirable user type' — plus robuste qu'un seul message fixe."""
    try:
        return (page.locator("text=PROBLEM WHILE TRYING TO CREATE NOTIFICATION").count() > 0
                or page.locator("text=undesirable user type").count() > 0)
    except Exception:
        return False

def capture_rejected_if_present(page, task_id, csv_amounts):
    """Capture (sans cliquer) un éventuel popup de rejet déjà affiché, quel que soit
    son message exact (voir REJECT_PATTERNS)."""
    try:
        if _reject_popup_present(page):
            body_text = page.locator("body").inner_text(timeout=2000)
            acc_id = extract_rejected_account_id(body_text)
            if acc_id:
                log(task_id, f"⚠️ Compte {acc_id} refusé (popup rejet) — "
                             f"montant {csv_amounts.get(acc_id, '?')}", "warn")
                return [{"account_id": acc_id, "amount": csv_amounts.get(acc_id, "")}]
            else:
                log(task_id, "⚠️ Popup de rejet détecté mais Account ID non reconnu — "
                             "message inconnu, ajoute un motif dans REJECT_PATTERNS", "warn")
    except Exception:
        pass
    return []

def handle_post_send_dialogs(page, task_id, csv_amounts, max_loops=50):
    """
    Boucle sur les popups qui suivent un clic Send : capture chaque compte refusé
    (Account ID + montant via csv_amounts, quel que soit le message exact — voir
    REJECT_PATTERNS) puis clique Yes pour continuer, et avale aussi les popups de
    confirmation génériques (Yes / Ok / OK / Confirm). S'arrête quand plus aucun
    popup actionnable. Retourne la liste des comptes refusés : [{account_id, amount}, ...]
    """
    rejected = []
    seen = set()
    for _ in range(max_loops):
        time.sleep(0.4)
        try:
            if _reject_popup_present(page):
                body_text = page.locator("body").inner_text(timeout=2000)
                acc_id = extract_rejected_account_id(body_text)
                if acc_id and acc_id not in seen:
                    seen.add(acc_id)
                    rejected.append({"account_id": acc_id, "amount": csv_amounts.get(acc_id, "")})
                    log(task_id, f"⚠️ Compte {acc_id} refusé (popup rejet) — "
                                 f"montant {csv_amounts.get(acc_id, '?')}", "warn")
                elif not acc_id:
                    log(task_id, "⚠️ Popup de rejet détecté mais Account ID non reconnu — "
                                 "message inconnu, ajoute un motif dans REJECT_PATTERNS", "warn")
                page.click("button:has-text('Yes')", timeout=8000)
                continue
        except Exception:
            pass
        try:
            btn = page.locator("button:has-text('Yes'), button:has-text('Ok'), "
                               "button:has-text('OK'), button:has-text('Confirm')")
            if btn.count() > 0 and btn.first.is_visible():
                btn.first.click(timeout=5000)
                continue
        except Exception:
            pass
        break
    return rejected

def upload_csv(page, csv_content, filename="bonus.csv"):
    with tempfile.NamedTemporaryFile(mode='w', suffix='.csv',
                                     delete=False, encoding='utf-8') as f:
        f.write(csv_content)
        tmp = f.name
    try:
        page.set_input_files("input[type='file']", tmp)
    finally:
        os.unlink(tmp)

def get_dates():
    today      = datetime.now()
    acceptance = today + timedelta(days=6)
    return {
        'expiration': today.strftime("%d/%m/%Y 00:00:00"),
        'acceptance': acceptance.strftime("%d/%m/%Y 00:00:00"),
    }

def get_page(p, task_id, slow_mo=300):
    """
    Se connecte au Chrome existant via CDP.
    Réutilise l'onglet backoffice déjà ouvert — n'en ouvre pas de nouveau.
    """
    try:
        log(task_id, f"Connexion à Chrome via CDP ({CDP_URL})...")
        browser = p.chromium.connect_over_cdp(CDP_URL, slow_mo=slow_mo)

        if not browser.contexts:
            log(task_id, "❌ Aucun contexte Chrome trouvé", "error")
            return None, None

        ctx = browser.contexts[0]
        pages = ctx.pages

        # Chercher une page déjà ouverte sur le backoffice meridianbet
        existing = None
        for pg in pages:
            if "meridianbet" in pg.url or "backoffice" in pg.url:
                existing = pg
                log(task_id, f"✅ Onglet backoffice trouvé : {pg.url}")
                break

        # Si aucun onglet backoffice trouvé, NE PAS deviner un onglet au hasard ni en
        # créer un vierge : ça garantissait un échec silencieux de chaque action en
        # aval (page pas connectée au backoffice), reporté comme autant d'erreurs
        # individuelles mystérieuses plutôt qu'une seule cause claire. Le process
        # Chrome CDP peut très bien tourner encore (process survit à la fermeture des
        # fenêtres sur macOS tant que l'app n'est pas quittée) sans qu'aucun onglet
        # backoffice ne soit ouvert — d'où le badge "CDP actif" qui semblait mentir.
        if not existing:
            log(task_id, "❌ Aucun onglet backoffice.meridianbet.com ouvert dans Chrome — "
                         "ouvre/connecte-toi d'abord dans la fenêtre Chrome CDP avant "
                         "de relancer l'envoi", "error")
            return None, None

        existing.bring_to_front()
        return browser, existing

    except Exception as e:
        log(task_id, f"❌ Impossible de se connecter à Chrome : {e}", "error")
        log(task_id, "⚠️ Lance Chrome avec le bouton 'Lancer Chrome' puis réessaie", "warn")
        return None, None

# ── CASINO ─────────────────────────────────────────────────────────────────
def run_casino(task_id, csv_content):
    try:
        with sync_playwright() as p:
            browser, page = get_page(p, task_id, slow_mo=200)
            if not page:
                tasks[task_id]["status"] = "error"
                tasks[task_id]["done"] = True
                return

            # Navigation directe vers l'édition (URL connue)
            log(task_id, "Navigation → Casino Bonus edit/1179...")
            page.goto("https://backoffice.meridianbet.com/#/app/promotions/casino-bonus/edit/1179",
                     timeout=100000)
            page.wait_for_load_state("domcontentloaded", timeout=15000)
            time.sleep(0.15)

            # Onglet Players
            log(task_id, "Onglet Players...")
            page.click("text=Players", timeout=20000)
            time.sleep(0.6)

            # Upload CSV via file chooser
            log(task_id, "Upload fichier Casino...")
            try:
                with page.expect_file_chooser() as fc_info:
                    page.click("button:has-text('Browse')", timeout=20000)
                file_chooser = fc_info.value
                import tempfile, os as _os
                with tempfile.NamedTemporaryFile(mode='w', suffix='.csv',
                                                 delete=False, encoding='utf-8') as f:
                    f.write(csv_content)
                    tmp = f.name
                file_chooser.set_files(tmp)
                _os.unlink(tmp)
                log(task_id, "✅ Fichier Casino uploadé")
            except Exception as e:
                log(task_id, f"⚠️ Upload : {e} — essai direct", "warn")
                upload_csv(page, csv_content, "casino_bonus.csv")
            time.sleep(1)

            rows = page.locator("table tbody tr").count()
            log(task_id, f"✅ {rows} joueurs chargés")
            csv_amounts = parse_account_amounts(csv_content)

            # Send
            log(task_id, "Envoi Casino...")
            page.click("button:has-text('Send')", timeout=20000)
            time.sleep(0.4)
            # Compte(s) refusé(s) ("undesirable user type") avant la confirmation
            tasks[task_id]["rejected"] = capture_rejected_if_present(page, task_id, csv_amounts)
            # Popup "FORWARD PROMMOTION" → Yes
            try:
                page.click("button:has-text('Yes')", timeout=15000)
                log(task_id, "✅ Confirmation Yes")
            except: pass
            time.sleep(0.4)
            # Popup SUCCESS → OK
            try:
                page.click("button:has-text('OK'), button:has-text('Ok')", timeout=10000)
            except: pass
            log(task_id, "✅ Casino bonus envoyé !", "success")
            # NE PAS fermer browser — Chrome reste ouvert
            tasks[task_id]["status"] = "done"

    except Exception as e:
        log(task_id, f"❌ {str(e)}", "error")
        tasks[task_id]["errors"].append(str(e))
        tasks[task_id]["status"] = "error"
    finally:
        tasks[task_id]["done"] = True

# ── CASHBACK ───────────────────────────────────────────────────────────────
def run_cashback(task_id, csv_content):
    try:
        with sync_playwright() as p:
            browser, page = get_page(p, task_id, slow_mo=300)
            if not page:
                tasks[task_id]["status"] = "error"
                tasks[task_id]["done"] = True
                return

            log(task_id, "Navigation → CASINO → Cashback...")
            page.goto("https://backoffice.meridianbet.com/#/app/casino/cashback", timeout=60000)
            # IMPORTANT : en navigation par hash (SPA), le bouton Browse de la page
            # PRÉCÉDENTE (ex: Casino Bonus) peut encore être dans le DOM pendant la
            # transition — on vérifie l'URL ET le marqueur pour ne pas remplir dessus.
            wait_for_route(page, task_id, "casino/cashback",
                           "button:has-text('Browse')", timeout=30000)
            log(task_id, "✅ Page Cashback chargée")
            time.sleep(0.5)

            log(task_id, "Upload fichier Cashback via Browse...")
            try:
                with page.expect_file_chooser() as fc_info:
                    page.click("button:has-text('Browse')", timeout=15000)
                file_chooser = fc_info.value
                import tempfile, os
                with tempfile.NamedTemporaryFile(mode='w', suffix='.csv',
                                                 delete=False, encoding='utf-8') as f:
                    f.write(csv_content)
                    tmp = f.name
                file_chooser.set_files(tmp)
                os.unlink(tmp)
                log(task_id, "✅ Fichier Cashback uploadé via file chooser")
            except Exception as e:
                log(task_id, f"⚠️ File chooser : {e} — essai direct", "warn")
                try:
                    upload_csv(page, csv_content, "cashback.csv")
                except Exception as e2:
                    log(task_id, f"❌ Upload Cashback : {e2}", "error")
                    raise
            time.sleep(1)

            # Vérifier que le fichier est bien chargé
            try:
                browse_field = page.locator("input[type='text']").first
                browse_value = browse_field.input_value(timeout=5000)
                if browse_value and len(browse_value) > 3:
                    log(task_id, f"✅ Fichier confirmé : {browse_value}")
                else:
                    log(task_id, "⚠️ Browse vide — retry upload...", "warn")
                    # Retry
                    with page.expect_file_chooser() as fc2:
                        page.click("button:has-text('Browse')", timeout=15000)
                    import tempfile as _t, os as _o
                    with _t.NamedTemporaryFile(mode='w', suffix='.csv', delete=False, encoding='utf-8') as f2:
                        f2.write(csv_content)
                        tmp2 = f2.name
                    fc2.value.set_files(tmp2)
                    _o.unlink(tmp2)
                    time.sleep(1.5)
                    browse_value2 = page.locator("input[type='text']").first.input_value(timeout=5000)
                    if not browse_value2 or len(browse_value2) <= 3:
                        raise Exception("Fichier non chargé après retry — envoi annulé")
                    log(task_id, f"✅ Retry OK : {browse_value2}")
            except Exception as ve:
                log(task_id, f"❌ {ve}", "error")
                raise

            csv_amounts = parse_account_amounts(csv_content)
            log(task_id, "Envoi Cashback...")
            page.wait_for_selector("button:has-text('Send')", timeout=15000)
            page.click("button:has-text('Send')", timeout=15000)
            time.sleep(0.5)

            # Compte(s) refusé(s) ("undesirable user type") avant la confirmation
            tasks[task_id]["rejected"] = capture_rejected_if_present(page, task_id, csv_amounts)

            # Popup "Are you sure?" → Yes
            try:
                page.click("button:has-text('Yes')", timeout=10000)
                log(task_id, "✅ Confirmation Yes cliquée")
            except:
                try:
                    page.click("button:has-text('Ok'), button:has-text('OK')", timeout=5000)
                except: pass

            # Vérifier que le popup SUCCESS apparaît (sinon l'envoi a échoué)
            try:
                page.wait_for_selector("text=SUCCESS, text=successfully", timeout=10000)
                log(task_id, "✅ Popup SUCCESS détecté")
                page.click("button:has-text('OK'), button:has-text('Ok')", timeout=5000)
                log(task_id, "✅ Popup SUCCESS fermé")
                log(task_id, "✅ Cashback envoyé !", "success")
                tasks[task_id]["status"] = "done"
            except:
                # Pas de popup SUCCESS — vérifier si erreur
                error_text = ""
                try:
                    error_text = page.locator("[class*='error'], [class*='alert']").first.inner_text(timeout=3000)
                except: pass
                if error_text:
                    log(task_id, f"❌ Erreur backoffice : {error_text}", "error")
                    raise Exception(f"Envoi échoué : {error_text}")
                else:
                    log(task_id, "⚠️ Popup SUCCESS non détecté — vérifier manuellement", "warn")
                    tasks[task_id]["status"] = "done"  # On marque done mais avec avertissement

    except Exception as e:
        log(task_id, f"❌ {str(e)}", "error")
        tasks[task_id]["errors"].append(str(e))
        tasks[task_id]["status"] = "error"
    finally:
        tasks[task_id]["done"] = True

# ── SPORT ──────────────────────────────────────────────────────────────────
def run_sport(task_id, csv_content, amount_label):
    try:
        with sync_playwright() as p:
            browser, page = get_page(p, task_id, slow_mo=300)
            if not page:
                tasks[task_id]["status"] = "error"
                tasks[task_id]["done"] = True
                return

            # Naviguer directement vers la page New Bonus Bulk
            log(task_id, "Navigation → NEW BONUS BULK...")
            page.goto("https://backoffice.meridianbet.com/#/app/bonus-manager/bonus-bulk-notification", timeout=100000)
            page.wait_for_load_state("domcontentloaded", timeout=15000)
            time.sleep(0.15)

            # Vérifier qu'on est sur la bonne page
            if "bonus-bulk" not in page.url:
                log(task_id, "Navigation vers Bonus Manager...")
                page.goto("https://backoffice.meridianbet.com/#/bonus-manager/bonus-bulk", timeout=100000)
                page.wait_for_load_state("domcontentloaded", timeout=15000)
                time.sleep(0.15)
                # Cliquer + Create Bonus Bulk (2ème bouton)
                log(task_id, "Clic + Create (Bonus Bulk)...")
                btns = page.locator("button:has-text('Create')")
                n = btns.count()
                log(task_id, f"  {n} bouton(s) Create trouvés")
                btns.nth(1 if n > 1 else 0).click(timeout=20000)
                time.sleep(0.15)

            # Upload CSV
            log(task_id, f"Upload Sport_{amount_label}...")
            upload_csv(page, csv_content, f"Sport_Daily_{amount_label}.csv")
            time.sleep(0.15)

            # Decocher Schedule Notification si coche
            log(task_id, "Schedule Notification...")
            try:
                sched_cb = page.locator("input[type='checkbox']").first
                if sched_cb.is_checked():
                    sched_cb.click()
                    log(task_id, "Schedule Notification decoché")
                else:
                    log(task_id, "Schedule Notification déjà décoché")
            except Exception as e:
                log(task_id, f"Schedule Notification : {e}", "warn")
            time.sleep(0.15)

            # Default Amount = 1
            log(task_id, "Default Amount = 1...")
            try:
                amt = page.locator("input[type='text']:not([disabled]), input[type='number']:not([disabled])").first
                amt.click(click_count=3)
                amt.fill("1")
                page.keyboard.press("Tab")
            except Exception as e:
                log(task_id, f"Default Amount : {e}", "warn")
            time.sleep(0.2)

            # Currency/Dates partagés avec Single Bonus ; Template utilise la branche
            # Bulk (is_bulk=True, sélecteur original restauré) dédiée à ce formulaire.
            template = f"CM Daily sport bonus {amount_label} XAF"
            fill_currency_dates_template(page, task_id, template=template, days=6, is_bulk=True)

            time.sleep(0.4)

            # Vérifier que le CSV est bien chargé avant d'envoyer
            log(task_id, "Vérification CSV...")
            no_data = page.locator("text=No data found").count()
            if no_data > 0:
                log(task_id, "⚠️ CSV vide — retry upload...", "warn")
                try:
                    with page.expect_file_chooser() as fc_retry:
                        page.click("button:has-text('Browse')", timeout=15000)
                    import tempfile as _tmp2, os as _os3
                    with _tmp2.NamedTemporaryFile(mode='w', suffix='.csv',
                                                   delete=False, encoding='utf-8') as fr:
                        fr.write(csv_content)
                        tmp_r = fr.name
                    fc_retry.value.set_files(tmp_r)
                    _os3.unlink(tmp_r)
                    time.sleep(1.5)
                    no_data2 = page.locator("text=No data found").count()
                    if no_data2 > 0:
                        raise Exception("CSV toujours vide apres retry")
                    log(task_id, "✅ CSV chargé après retry")
                except Exception as re_err:
                    log(task_id, f"❌ {re_err}", "error")
                    raise
            else:
                n_rows = page.locator("table tbody tr").count()
                log(task_id, f"✅ {n_rows} joueurs dans le CSV")

            # Send
            csv_amounts = parse_account_amounts(csv_content)
            log(task_id, f"Envoi Sport {amount_label}...")
            page.locator("button:has-text('Send')").last.click(timeout=20000)
            # Avale tous les popups qui suivent (confirmations + comptes refusés
            # "undesirable user type"), en capturant Account ID + montant de chacun
            rejected = handle_post_send_dialogs(page, task_id, csv_amounts)
            # Pour Sport, le CSV du bulk (Sport_Daily_<label>.csv) ne contient en général
            # QUE les Account ID — le montant est le même pour tous les comptes du fichier
            # (le champ "Default Amount" rempli avec amount_label, ex: "100" XAF), pas une
            # colonne par compte. Sans ce fallback, csv_amounts.get(acc_id) renvoie toujours
            # '' pour ce type de bonus → montant affiché vide dans le rapport des refusés.
            for r in rejected:
                if not r.get("amount"):
                    r["amount"] = amount_label
            tasks[task_id]["rejected"] = rejected
            if rejected:
                log(task_id, f"⚠️ {len(rejected)} compte(s) exclu(s) du bulk — "
                             f"à renvoyer en Single Bonus", "warn")
            log(task_id, f"✅ Sport {amount_label} XAF envoyé !", "success")
            tasks[task_id]["status"] = "done"

    except Exception as e:
        log(task_id, f"❌ {str(e)}", "error")
        tasks[task_id]["errors"].append(str(e))
        tasks[task_id]["status"] = "error"
    finally:
        tasks[task_id]["done"] = True

# ── ROUTES ─────────────────────────────────────────────────────────────────
@app.route("/status", methods=["GET"])
def status():
    # "chrome_cdp" = le PROCESS Chrome lancé avec --remote-debugging-port répond
    # encore sur 9222. Sur macOS, fermer la fenêtre Chrome (croix rouge) ne tue PAS
    # forcément le process (il faut Cmd+Q) — le process peut donc rester "actif" côté
    # CDP alors qu'aucune fenêtre n'est visible et qu'aucun onglet backoffice n'est
    # ouvert, ce qui faisait planter silencieusement TOUTE automatisation lancée
    # ensuite. "backoffice_tab" distingue ce cas : badge vert seulement si un vrai
    # onglet backoffice.meridianbet.com est ouvert, pas juste le process vivant.
    import urllib.request, json as _json
    chrome_ok = False
    backoffice_tab = False
    try:
        urllib.request.urlopen(CDP_URL + "/json/version", timeout=2)
        chrome_ok = True
    except Exception:
        chrome_ok = False
    if chrome_ok:
        try:
            with urllib.request.urlopen(CDP_URL + "/json/list", timeout=2) as r:
                targets = _json.loads(r.read().decode("utf-8", "ignore"))
            backoffice_tab = any(
                "meridianbet" in (t.get("url") or "") or "backoffice" in (t.get("url") or "")
                for t in targets
            )
        except Exception:
            backoffice_tab = False
    return jsonify({
        "ok": True,
        "server": "Pipeline CM Bonus Server",
        "chrome_cdp": chrome_ok,
        "backoffice_tab": backoffice_tab,
    })

@app.route("/send/casino", methods=["POST"])
def send_casino():
    data = request.get_json()
    csv_content = data.get("csv_content", "")
    if not csv_content: return jsonify({"error": "csv_content manquant"}), 400
    tid = make_task()
    log(tid, "🎰 Démarrage envoi Casino...")
    threading.Thread(target=run_casino, args=(tid, csv_content), daemon=True).start()
    return jsonify({"task_id": tid})

@app.route("/send/cashback", methods=["POST"])
def send_cashback():
    data = request.get_json()
    csv_content = data.get("csv_content", "")
    if not csv_content: return jsonify({"error": "csv_content manquant"}), 400
    tid = make_task()
    log(tid, "💸 Démarrage envoi Cashback...")
    threading.Thread(target=run_cashback, args=(tid, csv_content), daemon=True).start()
    return jsonify({"task_id": tid})

@app.route("/send/sport", methods=["POST"])
def send_sport():
    data = request.get_json()
    csv_content = data.get("csv_content", "")
    amount_label = str(data.get("amount_label", "100"))
    if not csv_content: return jsonify({"error": "csv_content manquant"}), 400
    tid = make_task()
    log(tid, f"⚽ Démarrage envoi Sport {amount_label}...")
    threading.Thread(target=run_sport, args=(tid, csv_content, amount_label), daemon=True).start()
    return jsonify({"task_id": tid})

@app.route("/task/<task_id>", methods=["GET"])
def get_task(task_id):
    if task_id not in tasks: return jsonify({"error": "task non trouvée"}), 404
    return jsonify(tasks[task_id])

@app.route("/open-chrome", methods=["POST"])
def open_chrome():
    """
    S'assure qu'une fenêtre Chrome CDP est active ET qu'un onglet backoffice y est
    ouvert. Utilise un profil séparé : ~/ChromeCDP — ne touche JAMAIS au Chrome
    principal de l'utilisateur.

    Sur macOS, fermer la fenêtre Chrome (croix rouge) ne tue pas le process tant que
    l'app n'est pas quittée (Cmd+Q) : le process CDP peut donc rester "actif" (port
    9222 répond) sans AUCUNE fenêtre ni onglet backoffice visible — ce qui faisait
    planter silencieusement TOUTE automatisation lancée ensuite (25/25 erreurs
    remontées par Abel, badge "CDP actif" alors que Chrome semblait fermé).

    IMPORTANT : ne JAMAIS appeler browser.new_context() via connect_over_cdp — un
    vrai Chrome (contrairement au Chromium embarqué par Playwright) répond "Browser
    context management is not supported" (erreur confirmée par Abel en test réel sur
    une première version de ce fix). On relance donc le binaire Chrome en ligne de
    commande avec le MÊME --user-data-dir dans les deux cas (process mort OU vivant
    sans onglet) : comme ce profil fait déjà tourner un process s'il est vivant,
    Chrome route l'appel vers lui et y ouvre juste une nouvelle fenêtre sur l'URL
    demandée (comportement "singleton" standard de Chrome) au lieu de démarrer un 2e
    process — strictement le même appel qu'on relance Chrome ou qu'on lui demande une
    fenêtre de plus.
    """
    import subprocess
    import urllib.request, json as _json

    def cdp_alive():
        try:
            urllib.request.urlopen(CDP_URL + "/json/version", timeout=2)
            return True
        except Exception:
            return False

    def has_backoffice_tab():
        try:
            with urllib.request.urlopen(CDP_URL + "/json/list", timeout=2) as r:
                targets = _json.loads(r.read().decode("utf-8", "ignore"))
            return any(
                "meridianbet" in (t.get("url") or "") or "backoffice" in (t.get("url") or "")
                for t in targets
            )
        except Exception:
            return False

    def launch_window():
        user_data_dir = os.path.expanduser("~/ChromeCDP")
        os.makedirs(user_data_dir, exist_ok=True)
        subprocess.Popen([
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "--remote-debugging-port=9222",
            f"--user-data-dir={user_data_dir}",
            "--no-first-run",
            "--no-default-browser-check",
            BACKOFFICE_URL,
        ])

    if not cdp_alive():
        launch_window()
        for _ in range(15):
            time.sleep(0.4)
            if cdp_alive():
                break
        if not cdp_alive():
            return jsonify({"ok": False, "msg": "Chrome n'a pas démarré. Réessaie."}), 500
        return jsonify({
            "ok": True,
            "msg": "✅ Fenêtre Chrome dédiée ouverte sur le backoffice — "
                   "connecte-toi puis reviens ici pour envoyer."
        })

    # Process déjà vivant — s'assurer qu'un onglet backoffice existe
    if has_backoffice_tab():
        return jsonify({"ok": True, "msg": "Chrome CDP actif avec un onglet backoffice déjà ouvert"})

    launch_window()
    for _ in range(15):
        time.sleep(0.4)
        if has_backoffice_tab():
            return jsonify({
                "ok": True,
                "msg": "✅ Nouvel onglet backoffice ouvert dans la fenêtre Chrome CDP "
                       "existante — connecte-toi puis reviens ici pour envoyer."
            })
    return jsonify({
        "ok": False,
        "msg": "Chrome CDP répond mais aucun onglet backoffice n'est apparu — "
               "ouvre-le manuellement dans la fenêtre Chrome CDP."
    }), 500

@app.route("/open-single-bonus", methods=["POST"])
def open_single_bonus():
    """
    Ouvre Single Bonus Notification dans le MÊME onglet (même Chrome, même page)
    que celui utilisé pour l'envoi des bulks — pas un nouvel onglet vierge, qui
    nécessite un rechargement complet de l'app et provoquait un timeout. Si un
    compte est fourni (account_id), pré-remplit Account ID / Amount / Currency /
    Dates / Template — mais ne clique JAMAIS Send, l'envoi reste manuel.
    """
    data = request.get_json(silent=True) or {}
    account_id = data.get("account_id")
    amount = data.get("amount")
    btype = data.get("btype")
    label = data.get("label")
    tid = make_task()
    try:
        with sync_playwright() as p:
            browser, page = get_page(p, tid, slow_mo=150)
            if not page:
                tasks[tid]["status"] = "error"
                return jsonify({"ok": False,
                    "msg": "Chrome CDP non accessible — clique d'abord 'Lancer Chrome'"}), 500

            log(tid, "Navigation → Single Bonus Notification...")
            page.goto(SINGLE_BONUS_URL, timeout=60000)
            wait_for_route(page, tid, "single-bonus-notification",
                           "input[type='text']", timeout=20000)
            page.bring_to_front()

            if account_id:
                template = None
                if btype == "sport" and label:
                    template = f"CM Daily sport bonus {label} XAF"
                fill_single_bonus(page, tid, account_id, amount, template)

            tasks[tid]["status"] = "done"
            return jsonify({"ok": True, "task_id": tid})
    except Exception as e:
        log(tid, f"❌ {str(e)}", "error")
        tasks[tid]["status"] = "error"
        return jsonify({"ok": False, "msg": str(e)}), 500
    finally:
        tasks[tid]["done"] = True

# ── Automatisation COMPLÈTE Single Bonus pour PLUSIEURS comptes refusés ─────
# single_bonus_auto_jobs[jid] = {
#   "accounts": [...], "index": 0, "results": [...], "done": bool,
#   "stop": bool, "task_id": str|None
# }
# Remplit ET clique Send pour chaque compte, à la suite, dans le même onglet.
# Garde-fou : avant de cliquer Send, fill_single_bonus() relit les champs
# Account ID / Amount tels qu'affichés dans le formulaire — si la valeur relue
# ne correspond pas exactement à celle qu'on voulait écrire (champ mal ciblé,
# montant manquant/mal extrait du CSV du bulk, etc.), le compte est SAUTÉ
# (status "skipped") plutôt que d'envoyer à l'aveugle un montant/compte
# potentiellement faux — ces comptes sautés restent à traiter via le bouton
# « Ouvrir » (manuel) sur la ligne correspondante.
single_bonus_auto_jobs = {}

def _run_single_bonus_auto(jid):
    job = single_bonus_auto_jobs[jid]
    accounts = job["accounts"]
    tid = make_task()
    job["task_id"] = tid
    try:
        with sync_playwright() as p:
            browser, page = get_page(p, tid, slow_mo=150)
            if not page:
                log(tid, "❌ Chrome CDP non accessible — clique d'abord 'Lancer Chrome'", "error")
                tasks[tid]["status"] = "error"
                return

            for i, acc in enumerate(accounts):
                if job.get("stop"):
                    log(tid, f"⏹ Automatisation arrêtée à [{i+1}/{len(accounts)}]", "warn")
                    break
                job["index"] = i
                acc_id = acc.get("account_id")
                log(tid, f"[{i+1}/{len(accounts)}] Single Bonus → {acc_id}...")
                try:
                    page.goto(SINGLE_BONUS_URL, timeout=60000)
                    wait_for_route(page, tid, "single-bonus-notification",
                                   "input[type='text']", timeout=20000)
                    page.bring_to_front()

                    template = None
                    if acc.get("btype") == "sport" and acc.get("label"):
                        template = f"CM Daily sport bonus {acc['label']} XAF"
                    account_ok, amount_ok = fill_single_bonus(
                        page, tid, acc_id, acc.get("amount"), template)

                    if not account_ok or not amount_ok:
                        log(tid, f"⏭️ {acc_id} SAUTÉ — vérification du formulaire échouée "
                                 f"(account_ok={account_ok}, amount_ok={amount_ok}) : "
                                 f"à renvoyer manuellement avec « Ouvrir »", "warn")
                        job["results"].append({**acc, "result": "skipped"})
                        continue

                    if click_send_and_confirm(page, tid):
                        log(tid, f"✅ Envoyé : {acc_id} · {acc.get('amount')} XAF", "success")
                        job["results"].append({**acc, "result": "sent"})
                    else:
                        log(tid, f"❌ {acc_id} : confirmation d'envoi non détectée — à vérifier", "error")
                        job["results"].append({**acc, "result": "error"})
                except Exception as e:
                    log(tid, f"❌ {acc_id} : {e}", "error")
                    job["results"].append({**acc, "result": "error"})
                time.sleep(0.3)

            if not job.get("stop"):
                sent = sum(1 for r in job["results"] if r["result"] == "sent")
                log(tid, f"✅ Automatisation terminée : {sent}/{len(accounts)} envoyés", "success")
            tasks[tid]["status"] = "done"
    except Exception as e:
        log(tid, f"❌ {str(e)}", "error")
        tasks[tid]["status"] = "error"
    finally:
        tasks[tid]["done"] = True
        job["done"] = True

@app.route("/single-bonus-auto/start", methods=["POST"])
def single_bonus_auto_start():
    """Démarre l'envoi automatique COMPLET (remplissage + clic Send + confirmation)
    pour la liste de comptes fournie, en tâche de fond — /single-bonus-auto/<jid>
    permet de suivre la progression en temps réel (polling)."""
    data = request.get_json(silent=True) or {}
    accounts = data.get("accounts") or []
    if not accounts:
        return jsonify({"ok": False, "msg": "Aucun compte fourni"}), 400
    _cleanup_old(single_bonus_auto_jobs)
    jid = str(uuid.uuid4())[:8]
    single_bonus_auto_jobs[jid] = {
        "accounts": accounts, "index": 0, "results": [],
        "done": False, "stop": False, "task_id": None, "created_at": time.time(),
    }
    threading.Thread(target=_run_single_bonus_auto, args=(jid,), daemon=True).start()
    return jsonify({"ok": True, "job_id": jid, "total": len(accounts)})

@app.route("/single-bonus-auto/<jid>", methods=["GET"])
def single_bonus_auto_status(jid):
    if jid not in single_bonus_auto_jobs:
        return jsonify({"ok": False, "msg": "Job non trouvé"}), 404
    job = single_bonus_auto_jobs[jid]
    logs = tasks.get(job["task_id"], {}).get("logs", []) if job["task_id"] else []
    return jsonify({
        "ok": True, "index": job["index"], "total": len(job["accounts"]),
        "results": job["results"], "done": job["done"], "logs": logs,
    })

@app.route("/single-bonus-auto/<jid>/stop", methods=["POST"])
def single_bonus_auto_stop(jid):
    if jid in single_bonus_auto_jobs:
        single_bonus_auto_jobs[jid]["stop"] = True
    return jsonify({"ok": True})

# ── Gestion pause/reprise ──────────────────────────────────────────────────
# sequences[task_id] = {
#   "order": [(btype, csv, label), ...],
#   "current": index en cours,
#   "results": [{btype, label, status}, ...],
#   "paused": bool,
#   "stop": bool
# }
sequences = {}

@app.route("/pause/<task_id>", methods=["POST"])
def pause_task(task_id):
    if task_id in sequences:
        sequences[task_id]["paused"] = True
        log(task_id, "⏸ Pause demandée — en attente de fin de l'envoi en cours...", "warn")
        return jsonify({"ok": True})
    return jsonify({"ok": False, "msg": "Tâche non trouvée"}), 404

@app.route("/resume/<task_id>", methods=["POST"])
def resume_task(task_id):
    if task_id in sequences:
        seq = sequences[task_id]
        seq["paused"] = False
        seq["stop"] = False
        log(task_id, f"▶ Reprise depuis [{seq['current']+1}/{len(seq['order'])}]...", "success")
        tasks[task_id]["status"] = "running"
        tasks[task_id]["done"] = False
        threading.Thread(target=_run_sequence_loop, args=(task_id,), daemon=True).start()
        return jsonify({"ok": True, "current": seq["current"]})
    return jsonify({"ok": False, "msg": "Tâche non trouvée"}), 404

@app.route("/stop/<task_id>", methods=["POST"])
def stop_task(task_id):
    if task_id in sequences:
        sequences[task_id]["stop"] = True
        sequences[task_id]["paused"] = False
        log(task_id, "⏹ Arrêt demandé...", "warn")
        return jsonify({"ok": True})
    return jsonify({"ok": False}), 404

@app.route("/sequence/<task_id>", methods=["GET"])
def get_sequence(task_id):
    if task_id not in sequences:
        return jsonify({"error": "non trouvée"}), 404
    seq = sequences[task_id]
    return jsonify({
        "current": seq["current"],
        "total": len(seq["order"]),
        "paused": seq["paused"],
        "stop": seq.get("stop", False),
        "results": seq["results"],
        "rejected": seq.get("rejected", []),
    })

def _run_sequence_loop(task_id):
    seq = sequences[task_id]
    order = seq["order"]
    while seq["current"] < len(order):
        # Vérifier stop
        if seq.get("stop"):
            log(task_id, f"⏹ Arrêté à [{seq['current']+1}/{len(order)}]", "warn")
            tasks[task_id]["status"] = "stopped"
            tasks[task_id]["done"] = True
            seq["finished"] = True  # arrêt définitif (pas de reprise) → purgeable
            return
        # Vérifier pause
        if seq["paused"]:
            log(task_id, f"⏸ En pause à [{seq['current']+1}/{len(order)}] — clic Reprendre pour continuer", "warn")
            tasks[task_id]["status"] = "paused"
            tasks[task_id]["done"] = True
            return

        i = seq["current"]
        btype, csv_content, label = order[i]
        log(task_id, f"[{i+1}/{len(order)}] ▶ {btype} {label or ''}...")

        sub_tid = make_task()
        if btype == "casino":
            run_casino(sub_tid, csv_content)
        elif btype == "cashback":
            run_cashback(sub_tid, csv_content)
        else:
            run_sport(sub_tid, csv_content, label)

        ok = tasks[sub_tid]["status"] == "done"
        seq["results"].append({
            "index": i, "btype": btype, "label": label or "",
            "status": "done" if ok else "error"
        })
        for racc in tasks[sub_tid].get("rejected", []):
            seq.setdefault("rejected", []).append({**racc, "btype": btype, "label": label or ""})
        if ok:
            log(task_id, f"  ✅ {btype} {label or ''} OK", "success")
        else:
            log(task_id, f"  ❌ {btype} {label or ''} ERREUR", "error")

        seq["current"] += 1
        time.sleep(0.15)

    done_count = sum(1 for r in seq["results"] if r["status"] == "done")
    log(task_id, f"✅ Séquence terminée : {done_count}/{len(order)} réussis", "success")
    tasks[task_id]["status"] = "done"
    tasks[task_id]["done"] = True
    seq["finished"] = True  # séquence allée au bout → purgeable

@app.route("/send/all", methods=["POST"])
def send_all():
    data = request.get_json()
    _cleanup_old(sequences, done_key="finished")
    tid = make_task()
    order = []
    if data.get("casino_csv"):
        order.append(("casino", data["casino_csv"], None))
    if data.get("cashback_csv"):
        order.append(("cashback", data["cashback_csv"], None))
    for sport in data.get("sport_files", []):
        order.append(("sport", sport["csv_content"], str(sport.get("amount_label", "100"))))

    sequences[tid] = {
        "order": order, "current": 0,
        "results": [], "rejected": [], "paused": False, "stop": False,
        "created_at": time.time(), "finished": False,
    }
    log(tid, f"🚀 Envoi séquentiel — {len(order)} fichiers")
    threading.Thread(target=_run_sequence_loop, args=(tid,), daemon=True).start()
    return jsonify({"task_id": tid, "total": len(order)})

if __name__ == "__main__":
    print("=" * 50)
    print("🚀 Pipeline CM — Bonus Server")
    print("   http://localhost:5001")
    print("   Ctrl+C pour arrêter")
    print("=" * 50)
    app.run(host="127.0.0.1", port=5001, debug=False)
