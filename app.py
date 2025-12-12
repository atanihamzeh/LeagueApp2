import os
import re
import math
import random
from typing import List, Dict, Optional

import pandas as pd
import streamlit as st

# =========================
# تنظیم مسیر پوشه‌ی لیگ‌ها
# =========================
# لیگ‌ها در پوشه‌ای به نام "leagues" کنار همین فایل ذخیره می‌شوند
BASE_DIR = os.path.join(os.path.dirname(__file__), "leagues")
os.makedirs(BASE_DIR, exist_ok=True)

# =========================
# مقداردهی اولیه session_state
# =========================

def init_state():
    if "app_mode" not in st.session_state:
        st.session_state.app_mode = "welcome"   # welcome | league

    if "current_league_path" not in st.session_state:
        st.session_state.current_league_path = None

    if "players" not in st.session_state:
        st.session_state.players: List[Dict] = []

    if "matches" not in st.session_state:
        st.session_state.matches: List[Dict] = []

    if "settings" not in st.session_state:
        st.session_state.settings = {
            "league_name": "",
            "tournament_type": "Swiss",
            "total_rounds": 5,
            "current_round": 0,
            "started": False,
        }

    if "next_player_id" not in st.session_state:
        st.session_state.next_player_id = 1

    if "next_match_id" not in st.session_state:
        st.session_state.next_match_id = 1

    if "view_round" not in st.session_state:
        st.session_state.view_round = 1

init_state()

# =========================
# توابع کمکی چندلیگی
# =========================

def slugify(name: str) -> str:
    name = name.strip()
    name = re.sub(r"\s+", "_", name)
    name = re.sub(r"[^0-9a-zA-Z_\-آ-ی]", "", name)
    return name or "league"

def league_file_path(league_name: str) -> str:
    slug = slugify(league_name)
    return os.path.join(BASE_DIR, f"league_{slug}.xlsx")

def list_existing_leagues():
    leagues = []
    for fname in os.listdir(BASE_DIR):
        if not fname.lower().endswith(".xlsx"):
            continue
        path = os.path.join(BASE_DIR, fname)
        try:
            xls = pd.ExcelFile(path)
            if "settings" not in xls.sheet_names:
                continue
            settings_df = pd.read_excel(xls, "settings")
            if settings_df.empty:
                continue
            s = settings_df.to_dict(orient="records")[0]
            leagues.append({
                "name": s.get("league_name", fname),
                "path": path,
                "type": s.get("tournament_type", "Unknown"),
                "current_round": int(s.get("current_round", 0)),
                "total_rounds": int(s.get("total_rounds", 0)),
            })
        except Exception:
            continue
    leagues.sort(key=lambda x: x["name"])
    return leagues

# =========================
# امتیاز و جدول
# =========================

def compute_scores() -> Dict[int, float]:
    scores = {p["id"]: 0.0 for p in st.session_state.players}
    for m in st.session_state.matches:
        res = m.get("result")
        if res is None:
            continue
        w, b = m["white_id"], m["black_id"]
        if res == "1-0":
            scores[w] += 1
        elif res == "0-1":
            scores[b] += 1
        elif res == "½-½":
            scores[w] += 0.5
            scores[b] += 0.5
        elif res == "bye":
            scores[w] += 1
    return scores

def get_player_name(pid: Optional[int]) -> str:
    if pid is None:
        return "BYE"
    for p in st.session_state.players:
        if p["id"] == pid:
            return p["name"]
    return "?"

def standings_table() -> pd.DataFrame:
    scores = compute_scores()
    data = []
    for p in st.session_state.players:
        data.append({"بازیکن": p["name"], "امتیاز": scores[p["id"]]})
    df = pd.DataFrame(data)
    df = df.sort_values(by=["امتیاز", "بازیکن"], ascending=[False, True]).reset_index(drop=True)
    df.index = df.index + 1
    return df

def matches_of_round(round_no: int) -> List[Dict]:
    return [m for m in st.session_state.matches if m["round"] == round_no]

def all_pairs_played() -> set:
    s = set()
    for m in st.session_state.matches:
        w, b = m["white_id"], m["black_id"]
        if w is None or b is None:
            continue
        s.add(frozenset({w, b}))
    return s

# =========================
# Pairing ها
# =========================

def generate_swiss_pairings() -> None:
    scores = compute_scores()
    players = st.session_state.players.copy()
    players.sort(key=lambda p: (-scores[p["id"]], p["name"]))
    played_pairs = all_pairs_played()
    unpaired_ids = [p["id"] for p in players]
    pairings = []
    bye_player = None

    while unpaired_ids:
        pid = unpaired_ids.pop(0)
        if not unpaired_ids:
            bye_player = pid
            break
        candidates = sorted(unpaired_ids, key=lambda oid: abs(scores[oid] - scores[pid]))
        opp = None
        for oid in candidates:
            if frozenset({pid, oid}) not in played_pairs:
                opp = oid
                break
        if opp is None:
            opp = candidates[0]
        unpaired_ids.remove(opp)
        pairings.append((pid, opp))

    current_round = st.session_state.settings["current_round"] + 1

    for white_id, black_id in pairings:
        st.session_state.matches.append({
            "id": st.session_state.next_match_id,
            "round": current_round,
            "white_id": white_id,
            "black_id": black_id,
            "result": None,
            "type": "Swiss",
        })
        st.session_state.next_match_id += 1

    if bye_player is not None:
        st.session_state.matches.append({
            "id": st.session_state.next_match_id,
            "round": current_round,
            "white_id": bye_player,
            "black_id": None,
            "result": "bye",
            "type": "Swiss",
        })
        st.session_state.next_match_id += 1

    st.session_state.settings["current_round"] = current_round
    st.session_state.settings["started"] = True
    st.session_state.view_round = current_round

def generate_round_robin_schedule() -> None:
    players_ids = [p["id"] for p in st.session_state.players]
    n = len(players_ids)
    if n < 2:
        return
    if n % 2 == 1:
        players_ids.append(None)
        n += 1

    rounds = n - 1
    current = list(players_ids)
    match_id = st.session_state.next_match_id

    for r in range(1, rounds + 1):
        half = n // 2
        left = current[:half]
        right = current[half:][::-1]

        for w, b in zip(left, right):
            if w is None or b is None:
                pid = w if b is None else b
                st.session_state.matches.append({
                    "id": match_id,
                    "round": r,
                    "white_id": pid,
                    "black_id": None,
                    "result": "bye",
                    "type": "Round-robin",
                })
            else:
                st.session_state.matches.append({
                    "id": match_id,
                    "round": r,
                    "white_id": w,
                    "black_id": b,
                    "result": None,
                    "type": "Round-robin",
                })
            match_id += 1

        fixed = current[0]
        rest = current[1:]
        rest = [rest[-1]] + rest[:-1]
        current = [fixed] + rest

    st.session_state.next_match_id = match_id
    st.session_state.settings["current_round"] = 1
    st.session_state.settings["total_rounds"] = rounds
    st.session_state.settings["started"] = True
    st.session_state.view_round = 1

def generate_knockout_round() -> None:
    settings = st.session_state.settings
    cr = settings["current_round"]

    if cr == 0:
        players_ids = [p["id"] for p in st.session_state.players]
    else:
        prev_matches = matches_of_round(cr)
        winners = []
        for m in prev_matches:
            res = m["result"]
            if res == "1-0" or res == "bye":
                winners.append(m["white_id"])
            elif res == "0-1":
                winners.append(m["black_id"])
        players_ids = winners

    if len(players_ids) < 2:
        st.warning("تعداد بازیکنان برای ساخت راند بعد کافی نیست.")
        return

    random.shuffle(players_ids)
    n = len(players_ids)
    if n % 2 == 1:
        players_ids.append(None)
        n += 1

    new_round = cr + 1
    match_id = st.session_state.next_match_id

    for i in range(0, n, 2):
        w = players_ids[i]
        b = players_ids[i + 1]
        if w is None or b is None:
            pid = w if b is None else b
            st.session_state.matches.append({
                "id": match_id,
                "round": new_round,
                "white_id": pid,
                "black_id": None,
                "result": "bye",
                "type": "Knockout",
            })
        else:
            st.session_state.matches.append({
                "id": match_id,
                "round": new_round,
                "white_id": w,
                "black_id": b,
                "result": None,
                "type": "Knockout",
            })
        match_id += 1

    st.session_state.next_match_id = match_id
    st.session_state.settings["current_round"] = new_round
    st.session_state.settings["started"] = True
    st.session_state.view_round = new_round

# =========================
# ذخیره / لود Excel
# =========================

def save_to_excel(path: str) -> None:
    players_df = pd.DataFrame(st.session_state.players)
    matches_df = pd.DataFrame(st.session_state.matches)
    settings_df = pd.DataFrame([st.session_state.settings])

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        players_df.to_excel(writer, sheet_name="players", index=False)
        matches_df.to_excel(writer, sheet_name="matches", index=False)
        settings_df.to_excel(writer, sheet_name="settings", index=False)

def load_from_excel(path: str) -> None:
    xls = pd.ExcelFile(path)
    players_df = pd.read_excel(xls, "players")
    matches_df = pd.read_excel(xls, "matches")
    settings_df = pd.read_excel(xls, "settings")

    st.session_state.players = players_df.to_dict(orient="records")
    st.session_state.matches = matches_df.to_dict(orient="records")
    st.session_state.settings = settings_df.to_dict(orient="records")[0]

    if st.session_state.players:
        st.session_state.next_player_id = max(p["id"] for p in st.session_state.players) + 1
    else:
        st.session_state.next_player_id = 1

    if st.session_state.matches:
        st.session_state.next_match_id = max(m["id"] for m in st.session_state.matches) + 1
        st.session_state.view_round = st.session_state.settings.get("current_round", 1) or 1
    else:
        st.session_state.next_match_id = 1
        st.session_state.view_round = 1

# =========================
# ظاهر و استایل ساده
# =========================

st.set_page_config(page_title="مدیر لیگ آزمایشگاهی", layout="wide")

st.markdown("""
<style>
    .big-title {
        font-size: 32px;
        font-weight: 700;
        color: #1f4e79;
    }
    .card {
        padding: 0.75rem 1rem;
        border-radius: 0.8rem;
        background-color: #f5f7fb;
        border: 1px solid #e0e4f0;
        margin-bottom: 0.5rem;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="big-title">🏆 مدیر لیگ آزمایشگاهی فیزیک</div>', unsafe_allow_html=True)
st.write("مدیریت لیگ‌های سویسی، دوره‌ای و حذفی با ذخیره در Excel و رابط گرافیکی چندلیگی.")

# =========================
# صفحه‌ی خوش‌آمدگویی
# =========================

def welcome_screen():
    st.markdown("---")
    st.subheader("مرحله ۱: انتخاب لیگ")

    leagues = list_existing_leagues()
    col1, col2 = st.columns(2)

    with col1:
        st.markdown("### ⏮ ادامه لیگ‌های قبلی")
        if leagues:
            options = [
                f"{l['name']}  (نوع: {l['type']}  | راند: {l['current_round']}/{l['total_rounds']})"
                for l in leagues
            ]
            idx = st.selectbox(
                "یک لیگ ناتمام یا ذخیره‌شده را انتخاب کن:",
                range(len(leagues)),
                format_func=lambda i: options[i],
            )
            if st.button("▶ ادامه این لیگ"):
                path = leagues[idx]["path"]
                load_from_excel(path)
                st.session_state.current_league_path = path
                st.session_state.app_mode = "league"
                st.rerun()
        else:
            st.info("فعلاً لیگی در پوشه‌ی لیگ‌ها ذخیره نشده است.")

    with col2:
        st.markdown("### 🆕 ساخت لیگ جدید")
        with st.form("new_league_form"):
            league_name = st.text_input("نام لیگ جدید", "لیگ آزمایشگاه ۱")
            t_type = st.selectbox("نوع لیگ", ["Swiss", "Round-robin", "Knockout"])
            total_rounds = st.number_input("تعداد راند (برای Swiss و League)", 1, 100, 5)
            create_btn = st.form_submit_button("✨ بساز و شروع کن")

        if create_btn:
            if not league_name.strip():
                st.warning("نام لیگ را وارد کن.")
            else:
                st.session_state.players = []
                st.session_state.matches = []
                st.session_state.settings = {
                    "league_name": league_name.strip(),
                    "tournament_type": t_type,
                    "total_rounds": int(total_rounds),
                    "current_round": 0,
                    "started": False,
                }
                st.session_state.next_player_id = 1
                st.session_state.next_match_id = 1
                st.session_state.view_round = 1

                path = league_file_path(league_name)
                st.session_state.current_league_path = path
                save_to_excel(path)

                st.session_state.app_mode = "league"
                st.success(f"لیگ «{league_name}» ساخته شد.")
                st.rerun()

# =========================
# صفحه‌ی مدیریت لیگ
# =========================

def league_screen():
    settings = st.session_state.settings
    league_name = settings.get("league_name", "بدون نام")
    t_type = settings.get("tournament_type", "Swiss")

    top_col1, top_col2, top_col3, top_col4 = st.columns([2, 1, 1, 1])

    with top_col1:
        st.markdown(f"### 🎮 لیگ فعلی: **{league_name}**")
        st.write(f"نوع لیگ: **{t_type}**")

    with top_col2:
        st.metric("راند فعلی", settings.get("current_round", 0))

    with top_col3:
        st.metric("تعداد بازیکن", len(st.session_state.players))

    with top_col4:
        if st.button("🏠 بازگشت به صفحه‌ی انتخاب لیگ"):
            st.session_state.app_mode = "welcome"
            st.rerun()

    st.markdown("---")

    tab_overview, tab_matches, tab_players, tab_settings = st.tabs(
        ["📊 نمای کلی", "🎯 راندها و بازی‌ها", "👥 بازیکن‌ها و سابقه", "⚙ تنظیمات و ذخیره"]
    )

    # ---------- تب نمای کلی ----------
    with tab_overview:
        colA, colB = st.columns([1.2, 1])
        with colA:
            st.subheader("جدول رده‌بندی")
            if st.session_state.players:
                st.dataframe(standings_table(), use_container_width=True, height=350)
            else:
                st.info("هنوز بازیکنی ثبت نشده است.")

        with colB:
            st.subheader("خلاصه لیگ")
            st.markdown('<div class="card">', unsafe_allow_html=True)
            st.write(f"نام لیگ: **{league_name}**")
            st.write(f"نوع لیگ: **{t_type}**")
            st.write(f"راند فعلی: **{settings.get('current_round', 0)}**")
            st.write(f"راند نمایشی: **{st.session_state.view_round}**")
            st.write(f"تعداد راند هدف: **{settings.get('total_rounds', 0)}**")
            st.markdown('</div>', unsafe_allow_html=True)

            st.markdown('<div class="card">', unsafe_allow_html=True)
            st.write("📂 مسیر ذخیره‌سازی:")
            st.code(st.session_state.current_league_path or "نامشخص", language="text")
            st.markdown('</div>', unsafe_allow_html=True)

    # ---------- تب راندها و بازی‌ها ----------
    with tab_matches:
        st.subheader("مدیریت راندها و بازی‌ها")

        # محاسبه حداکثر راند
        max_round = max(
            [m["round"] for m in st.session_state.matches],
            default=settings.get("current_round", 1),
        )
        if max_round < 1:
            max_round = 1

        col_nav1, col_nav2, col_nav3 = st.columns([2, 1, 1])

        with col_nav1:
            st.write("🔁 انتخاب راند برای نمایش و ویرایش:")
            if max_round < 2:
                st.info("فعلاً فقط یک راند موجود است. با ساخت راندهای بیشتر ناوبری فعال‌تر می‌شود.")
                st.session_state.view_round = 1
            else:
                view_round = st.slider(
                    "راند",
                    1,
                    max_round,
                    st.session_state.view_round,
                    key="view_round_slider",
                )
                st.session_state.view_round = view_round

        with col_nav2:
            st.write("حرکت سریع:")
            nav_prev = st.button("⬅ راند قبلی")
            nav_next = st.button("➡ راند بعدی")

        with col_nav3:
            nav_first = st.button("⏮ راند اول")
            nav_last = st.button("⏭ آخرین راند")

        if nav_prev:
            st.session_state.view_round = max(1, st.session_state.view_round - 1)
        if nav_next:
            st.session_state.view_round = min(max_round, st.session_state.view_round + 1)
        if nav_first:
            st.session_state.view_round = 1
        if nav_last:
            st.session_state.view_round = max_round

        st.info(f"در حال نمایش راند: **{st.session_state.view_round}** (بیشترین راند موجود: {max_round})")

        st.markdown("#### بازی‌های این راند")
        round_matches = matches_of_round(st.session_state.view_round)

        if not round_matches:
            st.warning("برای این راند هنوز بازی تعریف نشده است.")
        else:
            for m in round_matches:
                row1, row2, row3 = st.columns([2.3, 1.7, 1])
                with row1:
                    st.write(f"🎮 {get_player_name(m['white_id'])}  vs  {get_player_name(m['black_id'])}")
                with row2:
                    if m["black_id"] is None:
                        st.write("BYE (یک امتیاز)")
                    else:
                        res_key = f"res_{m['id']}"
                        current_res = m["result"] if m["result"] in ["1-0", "0-1", "½-½"] else "-"
                        res = st.selectbox(
                            "نتیجه",
                            ["-", "1-0", "0-1", "½-½"],
                            index=["-", "1-0", "0-1", "½-½"].index(current_res),
                            key=res_key,
                        )
                with row3:
                    if m["black_id"] is not None:
                        if st.button("ثبت", key=f"btn_{m['id']}"):
                            m["result"] = None if res == "-" else res
                            save_to_excel(st.session_state.current_league_path)
                            st.success("نتیجه ثبت شد.")
            st.markdown("---")

        # ساخت راند جدید
        st.markdown("#### تولید راند جدید")

        if t_type == "Swiss":
            if st.button("🎯 تولید Pairing راند بعد (Swiss)"):
                if len(st.session_state.players) < 2:
                    st.warning("حداقل دو بازیکن لازم است.")
                else:
                    if settings["current_round"] >= settings["total_rounds"]:
                        st.warning("به حداکثر تعداد راند تعیین‌شده رسیده‌اید (می‌توانید در تب تنظیمات افزایش دهید).")
                    else:
                        generate_swiss_pairings()
                        save_to_excel(st.session_state.current_league_path)
                        st.rerun()

        elif t_type == "Round-robin":
            col_rb1, col_rb2 = st.columns(2)
            with col_rb1:
                if st.button("📅 تولید برنامه کامل لیگ دوره‌ای (از ابتدا)"):
                    if len(st.session_state.players) < 2:
                        st.warning("حداقل دو بازیکن لازم است.")
                    else:
                        st.session_state.matches = []
                        generate_round_robin_schedule()
                        save_to_excel(st.session_state.current_league_path)
                        st.rerun()
            with col_rb2:
                st.info("در لیگ دوره‌ای همه‌ی راندها یکجا ساخته می‌شوند و با کنترل راند، آن‌ها را می‌بینی.")

        else:  # Knockout
            if st.button("🥊 تولید راند بعدی Knockout"):
                if len(st.session_state.players) < 2 and settings["current_round"] == 0:
                    st.warning("حداقل دو بازیکن لازم است.")
                else:
                    generate_knockout_round()
                    save_to_excel(st.session_state.current_league_path)
                    st.rerun()

    # ---------- تب بازیکن‌ها ----------
    with tab_players:
        left, right = st.columns([1.2, 1.8])

        with left:
            st.subheader("لیست بازیکن‌ها")
            if st.session_state.players:
                df_players = pd.DataFrame(
                    [{"ID": p["id"], "نام": p["name"]} for p in st.session_state.players]
                )
                st.dataframe(df_players, use_container_width=True, height=300)
            else:
                st.info("هیچ بازیکنی ثبت نشده است.")

            st.markdown("#### ➕ افزودن بازیکن جدید")
            with st.form("add_player_form"):
                new_name = st.text_input("نام بازیکن جدید")
                add_btn = st.form_submit_button("افزودن")
            if add_btn:
                if new_name.strip():
                    st.session_state.players.append(
                        {"id": st.session_state.next_player_id, "name": new_name.strip()}
                    )
                    st.session_state.next_player_id += 1
                    save_to_excel(st.session_state.current_league_path)
                    st.success(f"بازیکن «{new_name}» اضافه شد.")
                else:
                    st.warning("نام بازیکن را وارد کن.")

        with right:
            st.subheader("سابقه‌ی بازی‌های یک بازیکن")
            if st.session_state.players and st.session_state.matches:
                options = {p["name"]: p["id"] for p in st.session_state.players}
                selected = st.selectbox("بازیکن را انتخاب کن:", list(options.keys()))
                pid = options[selected]

                games = []
                for m in st.session_state.matches:
                    if pid in [m["white_id"], m["black_id"]]:
                        opponent_id = m["black_id"] if pid == m["white_id"] else m["white_id"]
                        opponent_name = get_player_name(opponent_id)
                        role = "سفید" if pid == m["white_id"] else "سیاه"
                        res = m["result"] if m["result"] else "-"
                        games.append({
                            "راند": m["round"],
                            "حریف": opponent_name,
                            "رنگ": role,
                            "نتیجه": res,
                        })
                if games:
                    df_games = pd.DataFrame(games).sort_values(by="راند")
                    st.dataframe(df_games, use_container_width=True, height=350)
                else:
                    st.info("این بازیکن هنوز بازی نکرده است.")
            else:
                st.info("برای نمایش سابقه، هم بازیکن و هم بازی لازم است.")

    # ---------- تب تنظیمات ----------
    with tab_settings:
        st.subheader("تنظیمات لیگ و ذخیره‌سازی")

        col_s1, col_s2 = st.columns(2)
        with col_s1:
            st.markdown("#### تنظیمات پایه لیگ")
            league_name_new = st.text_input("نام لیگ", settings.get("league_name", ""))
            t_type_new = st.selectbox(
                "نوع لیگ",
                ["Swiss", "Round-robin", "Knockout"],
                index=["Swiss", "Round-robin", "Knockout"].index(t_type),
            )
            total_rounds_new = st.number_input(
                "تعداد راند هدف (Swiss / League)",
                min_value=1, max_value=200,
                value=int(settings.get("total_rounds", 5)),
            )
            if st.button("💾 ذخیره تنظیمات لیگ"):
                st.session_state.settings["league_name"] = league_name_new.strip() or league_name
                st.session_state.settings["tournament_type"] = t_type_new
                st.session_state.settings["total_rounds"] = int(total_rounds_new)
                new_path = league_file_path(st.session_state.settings["league_name"])
                st.session_state.current_league_path = new_path
                save_to_excel(new_path)
                st.success("تنظیمات ذخیره شد.")

        with col_s2:
            st.markdown("#### مدیریت فایل")
            if st.button("💾 ذخیره وضعیت فعلی لیگ در Excel"):
                save_to_excel(st.session_state.current_league_path)
                st.success("لیگ در فایل Excel ذخیره شد.")

            st.write("📁 مسیر پوشه لیگ‌ها:")
            st.code(BASE_DIR, language="text")

            if st.button("🧹 (خطرناک) ریست کامل این لیگ"):
                st.warning("اگر می‌خواهی کامل از صفر شروع کنی، بعد از این کار صفحه را رفرش کن.")
                st.session_state.players = []
                st.session_state.matches = []
                st.session_state.settings["current_round"] = 0
                st.session_state.view_round = 1
                save_to_excel(st.session_state.current_league_path)

# =========================
# اجرای صفحه‌ی مناسب
# =========================

if st.session_state.app_mode == "welcome":
    welcome_screen()
else:
    league_screen()
