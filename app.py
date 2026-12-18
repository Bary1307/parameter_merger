"""Sjednocení filtračních parametrů v Shoptet exportu (Streamlit)."""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
import streamlit as st

import core
from core import PREFIX, short

st.set_page_config(page_title="Sjednocení parametrů", layout="wide")

PROFILE_FILE = Path(__file__).with_name("profile.json")
STEPS = ["1 · Nahrání", "2 · Skupiny a hodnoty", "3 · Prázdné parametry", "4 · Kontrola a export"]


# ---------------------------------------------------------------- stav
def init_state():
    ss = st.session_state
    ss.setdefault("df", None)
    ss.setdefault("filename", "")
    ss.setdefault("stats", None)
    ss.setdefault("suggestions", None)
    ss.setdefault("result", None)
    ss.setdefault("report", None)
    ss.setdefault("step", STEPS[0])
    if "profile" not in ss:
        if PROFILE_FILE.exists():
            try:
                ss.profile = core.load_profile(PROFILE_FILE.read_text(encoding="utf-8"))
            except Exception:
                ss.profile = core.empty_profile()
        else:
            ss.profile = core.empty_profile()


init_state()
ss = st.session_state


def invalidate():
    ss.result = None
    ss.report = None


def used_as_target() -> set[str]:
    return {g["target"] for g in ss.profile["groups"]}


def used_as_source() -> set[str]:
    return {s["col"] for g in ss.profile["groups"] for s in g["sources"]}


def best_target(members: list[str]) -> str:
    st_ = ss.stats.set_index("sloupec")
    return max(members, key=lambda c: st_.at[c, "vyplněno"])


def make_group(target: str, members: list[str]) -> dict:
    st_ = ss.stats.set_index("sloupec")
    g = core.new_group(target)
    g["target_unit"] = st_.at[target, "jednotka"]
    for c in members:
        if c != target:
            g["sources"].append({"col": c, "unit": st_.at[c, "jednotka"], "factor": None})
    return g


# ---------------------------------------------------------------- postranní panel
with st.sidebar:
    st.title("Parametry Shoptetu")
    ss.step = st.radio("Krok", STEPS, index=STEPS.index(ss.step), label_visibility="collapsed")
    if ss.df is not None:
        st.caption(f"{ss.filename}\n\n{len(ss.df):,} řádků · {len(core.param_columns(ss.df)):,} parametrů".replace(",", " "))
    st.divider()
    st.download_button(
        "Stáhnout profil (JSON)",
        core.dump_profile(ss.profile),
        file_name="profile.json",
        mime="application/json",
        width="stretch",
    )
    up = st.file_uploader("Nahrát profil", type=["json"], key="profile_upload")
    if up is not None and ss.get("_loaded_profile") != up.file_id:
        ss.profile = core.load_profile(up.getvalue())
        ss._loaded_profile = up.file_id
        invalidate()
        st.rerun()
    st.caption("Streamlit Cloud si soubory mezi spuštěními nepamatuje – profil si po práci stáhněte a příště nahrajte (nebo ho uložte do repozitáře jako profile.json).")

# ---------------------------------------------------------------- 1 nahrání
if ss.step == STEPS[0]:
    st.header("Nahrání exportu")
    f = st.file_uploader("Shoptet export produktů (xlsx nebo csv)", type=["xlsx", "xlsm", "csv"])
    if f is not None and ss.get("_loaded_file") != f.file_id:
        with st.spinner("Načítám soubor…"):
            ss.df = core.load_table(f, f.name)
        ss.filename = f.name
        ss._loaded_file = f.file_id
        ss.stats = core.column_stats(ss.df, core.param_columns(ss.df))
        ss.suggestions = None
        invalidate()
    if ss.df is not None:
        cols = core.param_columns(ss.df)
        if not cols:
            st.error(f"V souboru nejsou žádné sloupce začínající „{PREFIX}“. Je to opravdu export produktů ze Shoptetu?")
            st.stop()
        stt = ss.stats
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Řádků", f"{len(ss.df):,}".replace(",", " "))
        c2.metric("Filtrační parametry", f"{len(cols):,}".replace(",", " "))
        c3.metric("Úplně prázdné", int((stt["vyplněno"] == 0).sum()))
        c4.metric("Vyplněné ≤ 3 produkty", int(((stt["vyplněno"] > 0) & (stt["vyplněno"] <= 3)).sum()))
        d = core.diff_columns(ss.profile, cols)
        if ss.profile["groups"] or ss.profile.get("ignored_columns"):
            st.success(f"Profil: {len(ss.profile['groups'])} skupin. Nové sloupce, které profil nezná: {len(d['nove'])}.")
            if d["chybi"]:
                st.warning(f"Profil odkazuje na {len(d['chybi'])} sloupců, které v tomto souboru nejsou (jen se přeskočí).")
        st.info("Pokračujte krokem „2 · Skupiny a hodnoty“.")
    else:
        st.caption("Soubor se zpracovává v paměti, nic se neposílá mimo appku.")

# ---------------------------------------------------------------- 2 skupiny
elif ss.step == STEPS[1]:
    if ss.df is None:
        st.warning("Nejdřív nahrajte soubor.")
        st.stop()
    cols = core.param_columns(ss.df)
    stt = ss.stats.set_index("sloupec")
    st.header("Skupiny a hodnoty")

    syn = ss.profile.get("synonyms", {})
    ignored = set(ss.profile.get("ignored_columns", []))

    # --- hlavní parametry (uzamčené)
    st.subheader("Hlavní parametry 🔒")
    st.caption("Hlavní parametr je sloupec vhodný pro filtrování (u vás dřív označený žlutě). Ostatní podobné sloupce se slijí do něj. "
               "Uzamčený hlavní sloupec appka nikdy nepřepíše do jiného a je uložený v profilu pro příští importy.")
    cm1, cm2 = st.columns([3, 1])
    free_for_master = [c for c in cols if c not in used_as_target() and c not in used_as_source() and c not in ignored]
    newm = cm1.selectbox("Přidat hlavní parametr", [""] + free_for_master, key="new_master",
                         format_func=lambda c: f"{short(c)} ({int(stt.at[c, 'vyplněno'])})" if c else "— vyberte sloupec —")
    if newm and cm2.button("Přidat jako hlavní", width="stretch"):
        ss.profile["groups"].append(make_group(newm, [newm]))
        invalidate()
        st.rerun()
    if ss.profile["groups"]:
        st.write("  ".join(f"🔒 **{short(g['target'])}** ({len(g['sources'])})" for g in ss.profile["groups"]))

    # --- nezařazené sloupce, které se podobají hlavním
    masters = [g["target"] for g in ss.profile["groups"]]
    if masters:
        pool = [c for c in cols if c not in used_as_target() and c not in used_as_source() and c not in ignored]
        found = core.match_to_masters(masters, pool, syn)
        rows = [(c, m) for m, cs in found.items() for c in cs]
        known_new = set(core.diff_columns(ss.profile, cols)["nove"])
        st.subheader(f"Nezařazené sloupce podobné hlavním ({len(rows)})")
        if rows:
            st.caption("Zaškrtnuté se přiřadí k hlavnímu parametru. Co do skupiny nepatří, označte „nesloučit“ a appka si to zapamatuje.")
            tab = pd.DataFrame({"přiřadit": True, "sloupec": [short(c) for c, _ in rows],
                                "vyplněno": [int(stt.at[c, "vyplněno"]) for c, _ in rows],
                                "jednotka": [stt.at[c, "jednotka"] for c, _ in rows],
                                "hlavní parametr": [short(m) for _, m in rows],
                                "nový v souboru": [c in known_new for c, _ in rows]})
            ed = st.data_editor(tab, hide_index=True, width="stretch", key=f"match_{abs(hash(tuple(c for c, _ in rows)))}",
                                disabled=["sloupec", "vyplněno", "jednotka", "hlavní parametr", "nový v souboru"])
            b1, b2 = st.columns(2)
            if b1.button("Přiřadit zaškrtnuté k hlavním parametrům", type="primary"):
                by_t = {g["target"]: g for g in ss.profile["groups"]}
                for i, (c, m) in enumerate(rows):
                    if ed.iloc[i]["přiřadit"]:
                        by_t[m]["sources"].append({"col": c, "unit": stt.at[c, "jednotka"], "factor": None})
                invalidate()
                st.rerun()
            if b2.button("Nesloučit zaškrtnuté (zapamatovat)"):
                for i, (c, m) in enumerate(rows):
                    if ed.iloc[i]["přiřadit"]:
                        ss.profile.setdefault("ignored_columns", []).append(c)
                invalidate()
                st.rerun()
        else:
            st.caption("Žádné další podobné sloupce. Ostatní můžete ke skupině přidat ručně v jejím rozbalovacím okně níže.")

    # --- návrh
    with st.expander("Návrh skupin podobných názvů (bez hlavního parametru)", expanded=False):
        syn_txt = st.text_input(
            "Vlastní synonyma (volitelně) – ve tvaru váha=hmotnost, tloušťka=hrubka",
            value=", ".join(f"{k}={v}" for k, v in ss.profile["synonyms"].items()),
        )
        syn = {}
        for part in syn_txt.split(","):
            if "=" in part:
                a, b = part.split("=", 1)
                syn[core._strip_accents(a.strip().lower())] = core._strip_accents(b.strip().lower())
        ss.profile["synonyms"] = syn
        if st.button("Najít podobné parametry"):
            free = [c for c in cols if c not in used_as_target() and c not in used_as_source()]
            ss.suggestions = core.suggest_groups(free, syn)
        if ss.suggestions is not None:
            st.caption(f"Nalezeno {len(ss.suggestions)} návrhů. Je to jen nápověda – zaškrtněte jen ty, které opravdu patří k sobě.")
            picked = []
            for i, grp in enumerate(ss.suggestions):
                names = " | ".join(f"{short(c)} ({int(stt.at[c, 'vyplněno'])})" for c in grp)
                if st.checkbox(names, key=f"sug{i}"):
                    picked.append(grp)
            if picked and st.button(f"Vytvořit {len(picked)} skupin z vybraných"):
                for grp in picked:
                    ss.profile["groups"].append(make_group(best_target(grp), grp))
                ss.suggestions = None
                invalidate()
                st.rerun()

    # --- ruční skupina
    with st.expander("Přidat skupinu ručně (hlavní + zdroje najednou)"):
        free = [c for c in cols if c not in used_as_source() and c not in used_as_target()]
        members = st.multiselect("Sloupce, které patří k sobě (číslo v závorce = vyplněno u produktů)", free,
                                 format_func=lambda c: f"{short(c)} ({int(stt.at[c, 'vyplněno'])})", key="manual_members")
        if members:
            tgt = st.selectbox("Hlavní sloupec", members, index=members.index(best_target(members)),
                               format_func=lambda c: short(c), key="manual_target")
            if st.button("Vytvořit skupinu"):
                ss.profile["groups"].append(make_group(tgt, members))
                invalidate()
                st.rerun()

    # --- skupiny
    st.subheader(f"Skupiny a jejich zdroje ({len(ss.profile['groups'])})")
    unit_choices = [""] + core.known_units()
    remove = None
    for gi, g in enumerate(ss.profile["groups"]):
        lock = "🔒 " if g.get("locked", True) else ""
        with st.expander(f"{lock}{short(g['target'])}  ←  {len(g['sources'])} zdrojů", expanded=False):
            if not g["sources"]:
                st.caption("Zatím bez zdrojů. Přidejte je níže nebo v sekci „Nezařazené sloupce podobné hlavním“.")
            c1, c2, c3 = st.columns([3, 1, 1])
            c1.markdown(f"**Hlavní sloupec:** {short(g['target'])}  \nvyplněno u {int(stt.at[g['target'], 'vyplněno']) if g['target'] in stt.index else 0} produktů")
            g["locked"] = c2.checkbox("Uzamknout", value=g.get("locked", True), key=f"lock{gi}",
                                      help="Uzamčený hlavní sloupec nelze v jiné skupině použít jako zdroj.")
            cur = g.get("target_unit", "")
            g["target_unit"] = c3.selectbox("Jednotka cíle", unit_choices + ([cur] if cur not in unit_choices else []),
                                            index=(unit_choices + [cur]).index(cur) if cur in unit_choices or cur else 0,
                                            key=f"tu{gi}", help="Prázdné = hodnoty se kopírují beze změny jednotky.")
            rows = pd.DataFrame(
                [{"zdroj": short(s["col"]), "vyplněno": int(stt.at[s["col"], "vyplněno"]) if s["col"] in stt.index else 0,
                  "jednotka": s.get("unit", ""), "faktor (vol.)": s.get("factor") or ""} for s in g["sources"]]
            )
            if len(rows):
                ed = st.data_editor(rows, key=f"src{gi}", hide_index=True, width="stretch",
                                    disabled=["zdroj", "vyplněno"],
                                    column_config={"jednotka": st.column_config.TextColumn(help="Jednotka hodnot bez jednotky v buňce"),
                                                   "faktor (vol.)": st.column_config.TextColumn(help="Ručně přepíše převodní faktor, např. 0,001")})
                for si, s in enumerate(g["sources"]):
                    s["unit"] = str(ed.iloc[si]["jednotka"] or "")
                    fac = str(ed.iloc[si]["faktor (vol.)"] or "").strip()
                    s["factor"] = fac or None
            free = [c for c in cols if c not in used_as_source() and c not in used_as_target()]
            add = st.multiselect("Přidat další zdrojové sloupce", free, key=f"add{gi}", format_func=lambda c: short(c))
            b1, b2 = st.columns(2)
            if add and b1.button("Přidat do skupiny", key=f"addb{gi}"):
                for c in add:
                    g["sources"].append({"col": c, "unit": stt.at[c, "jednotka"], "factor": None})
                invalidate()
                st.rerun()
            if b2.button("Smazat skupinu", key=f"del{gi}"):
                remove = gi
    if remove is not None:
        ss.profile["groups"].pop(remove)
        invalidate()
        st.rerun()

    errs = core.validate_profile(ss.profile)
    for e in errs:
        st.error(e)

    # --- desetinné oddělovače
    st.subheader("Desetinný oddělovač")
    modes = {"keep": "neměnit", "comma": "čárka (1,5)", "dot": "tečka (1.5)"}
    dflt = st.radio("Pro celý soubor", list(modes), format_func=modes.get,
                    index=list(modes).index(ss.profile["decimal"].get("default", "keep")), horizontal=True)
    ss.profile["decimal"]["default"] = dflt
    mixed = stt[(stt["tečka"] > 0) & (stt["vyplněno"] > 0)].copy()
    st.caption(f"Sloupce, kde se vyskytuje desetinná tečka: {len(mixed)}. Tady můžete nastavit výjimky po sloupcích.")
    if len(mixed):
        over = ss.profile["decimal"].get("columns", {})
        tab = pd.DataFrame({"sloupec": [short(c) for c in mixed.index],
                            "čárka": mixed["čárka"].values, "tečka": mixed["tečka"].values,
                            "režim": [over.get(c, "výchozí") for c in mixed.index]})
        ed = st.data_editor(tab, hide_index=True, width="stretch", key="dec_editor",
                            disabled=["sloupec", "čárka", "tečka"],
                            column_config={"režim": st.column_config.SelectboxColumn(options=["výchozí", "keep", "comma", "dot"])})
        newover = {}
        for i, c in enumerate(mixed.index):
            m = ed.iloc[i]["režim"]
            if m != "výchozí":
                newover[c] = m
        ss.profile["decimal"]["columns"] = newover
    invalidate_btn = st.button("Uložit změny a přepočítat náhled")
    if invalidate_btn:
        invalidate()
        st.success("Změny uloženy. V kroku 4 se použijí při přepočtu.")

# ---------------------------------------------------------------- 3 prázdné
elif ss.step == STEPS[2]:
    if ss.df is None:
        st.warning("Nejdřív nahrajte soubor.")
        st.stop()
    cols = core.param_columns(ss.df)
    stt = ss.stats
    st.header("Prázdné a nepoužité parametry")
    empty_now = stt[stt["vyplněno"] == 0]["sloupec"].tolist()
    merged = [s["col"] for g in ss.profile["groups"] for s in g["sources"]]
    rare = stt[(stt["vyplněno"] > 0) & (stt["vyplněno"] <= 3)]
    c1, c2, c3 = st.columns(3)
    c1.metric("Úplně prázdné sloupce", len(empty_now))
    c2.metric("Sloučené zdrojové sloupce", len(merged))
    c3.metric("Skoro nepoužité (≤ 3 produkty)", len(rare))
    st.markdown(
        "- **Prázdné sloupce** se z importního souboru vyhodí, v Shoptetu ale parametr zůstane existovat.\n"
        "- **Sloučené zdroje** se v souboru nechají prázdné, aby import vyčistil hodnoty u produktů. Až budou prázdné i v Shoptetu, parametr smažete v administraci."
    )
    st.subheader("Seznam parametrů ke smazání v administraci Shoptetu")
    todel = pd.DataFrame(
        [{"parametr": short(c), "důvod": "prázdný u všech produktů"} for c in empty_now]
        + [{"parametr": short(c), "důvod": "sloučen do hlavního sloupce (smazat po importu)"} for c in merged]
    )
    st.dataframe(todel, width="stretch", hide_index=True)
    st.download_button("Stáhnout seznam (CSV)", todel.to_csv(index=False, sep=";").encode("utf-8-sig"),
                       "parametry_ke_smazani.csv", "text/csv")
    with st.expander("Skoro nepoužité parametry (jen informativně)"):
        st.dataframe(rare[["název", "vyplněno"]], width="stretch", hide_index=True)

# ---------------------------------------------------------------- 4 kontrola a export
else:
    if ss.df is None:
        st.warning("Nejdřív nahrajte soubor.")
        st.stop()
    st.header("Kontrola a export")
    errs = core.validate_profile(ss.profile)
    for e in errs:
        st.error(e)
    cA, cB = st.columns(2)
    ss.profile["conflict_rule"] = cA.radio(
        "Když má produkt hodnotu v hlavním i zdrojovém sloupci a liší se",
        ["target", "source"], format_func={"target": "ponechat hlavní sloupec", "source": "přepsat hodnotou ze zdroje"}.get,
        index=["target", "source"].index(ss.profile.get("conflict_rule", "target")))
    ss.profile["clear_sources"] = cB.checkbox("Vyprázdnit sloučené zdrojové sloupce", value=ss.profile.get("clear_sources", True))
    if st.button("Spočítat", type="primary", disabled=bool(errs)):
        with st.spinner("Počítám…"):
            ss.result, ss.report = core.apply_profile(ss.df, ss.profile)
    if ss.result is not None:
        rep = ss.report
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Zkopírováno hodnot", rep.copied)
        m2.metric("Z toho přepočteno jednotek", rep.converted)
        m3.metric("Upravené desetinné oddělovače", rep.decimal_changes)
        m4.metric("Změněných řádků", rep.changed_rows)
        if rep.conflicts:
            with st.expander(f"Konflikty ({len(rep.conflicts)}) – produkt má v obou sloupcích různé hodnoty"):
                st.dataframe(pd.DataFrame(rep.conflicts, columns=["kód", "hlavní sloupec", "hodnota hlavního", "zdroj", "hodnota zdroje"]),
                             width="stretch", hide_index=True)
        if rep.unconverted:
            with st.expander(f"Nepřepočítáno ({len(rep.unconverted)}) – zkontrolovat ručně"):
                st.dataframe(pd.DataFrame(rep.unconverted, columns=["kód", "zdroj", "hodnota", "důvod"]),
                             width="stretch", hide_index=True)
        tcols = [g["target"] for g in ss.profile["groups"] if g["target"] in ss.result.columns]
        if tcols:
            with st.expander("Náhled před / po (hlavní sloupce, změněné řádky)", expanded=True):
                pick = st.selectbox("Hlavní sloupec", tcols, format_func=short)
                chg = ss.result.attrs["changed_mask"]
                idx = ss.result.index[chg & (ss.result[pick] != ss.df[pick])][:200]
                st.dataframe(pd.DataFrame({"kód": ss.df.loc[idx, "code"], "před": ss.df.loc[idx, pick], "po": ss.result.loc[idx, pick]}),
                             width="stretch", hide_index=True)

        st.subheader("Export")
        o1, o2, o3 = st.columns(3)
        only_changed = o1.checkbox("Jen změněné řádky", value=True, help="Menší soubor, import se dotkne jen upravených produktů.")
        drop_empty = o2.checkbox("Vyhodit prázdné sloupce", value=True)
        keep_cleared = o3.checkbox("Sloučené zdroje nechat prázdné", value=True,
                                   help="Aby import hodnoty u produktů opravdu smazal.")
        exp, info = core.build_export(ss.result, ss.profile, only_changed, drop_empty, keep_cleared)
        st.caption(f"Výstup: {len(exp):,} řádků × {exp.shape[1]:,} sloupců · vyhozeno prázdných sloupců: {len(info['empty_cols'])} · "
                   f"prázdných sloupců ponechaných ke čištění: {len(info['cleared_cols'])}".replace(",", " "))
        fmt = st.radio("Formát", ["xlsx", "csv"], horizontal=True)
        stem = Path(ss.filename).stem
        if st.button("Připravit soubor ke stažení"):
            with st.spinner("Zapisuji soubor…"):
                if fmt == "xlsx":
                    ss.export_blob = (core.to_xlsx_bytes(exp), f"{stem}_upraveno.xlsx",
                                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                else:
                    ss.export_blob = (core.to_csv_bytes(exp), f"{stem}_upraveno.csv", "text/csv")
        if ss.get("export_blob"):
            data, name, mime = ss.export_blob
            st.download_button(f"Stáhnout {name}", data, name, mime, type="primary")
        st.caption("Před prvním velkým importem vyzkoušejte soubor na pár produktech a zkontrolujte, jak Shoptet s prázdnými buňkami naloží.")
