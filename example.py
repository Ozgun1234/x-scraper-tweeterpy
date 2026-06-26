"""
TweeterPy - X (Twitter) Scraper & API Client Example & Excel Exporter
This script demonstrates how to programmatically use TweeterPy to:
1. Initialize the client and set session auth_token.
2. Fetch user profile metadata, followers, and following.
3. Fetch user timeline tweets.
4. Search tweets by keyword.
5. Export all collected data into a styled, multi-sheet Excel file.

Known Issue (June 2026):
TweeterPy may raise "Couldn't find guest token" or fail to extract API metadata
due to X frontend migrations and payload key changes.
"""
from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from tweeterpy import TweeterPy
from tweeterpy import util

# Load cookies/tokens
AUTH_TOKEN = os.environ.get("X_AUTH_TOKEN", "1841848e8fc4d4b617adb10ff00e78e347fe3d6f")


def get_nested(d: dict, keys: list[str], default: Any = None) -> Any:
    """Helper to safely fetch nested values from dict."""
    for key in keys:
        if isinstance(d, dict) and key in d:
            d = d[key]
        else:
            return default
    return d


def create_excel_report(
    file_path: str | Path,
    profile: dict[str, Any] | None,
    followers: list[dict[str, Any]],
    following: list[dict[str, Any]],
    tweets: list[dict[str, Any]],
    search_tweets: list[dict[str, Any]],
    error_message: str | None = None
) -> None:
    """
    Exports all collected TweeterPy data to a single Excel file with multiple sheets.
    If an error occurs, writes the error status report.
    """
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Profil / Sistem Durumu
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Sistem Durumu ve Profil")
    ws_profile.append(["X Profil Analiz Raporu (TweeterPy)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([])

    if error_message:
        ws_profile.append(["❌ HATA RAPORU"])
        ws_profile.append([error_message])
        ws_profile.cell(row=3, column=1).font = Font(name="Calibri", size=12, bold=True, color="FF0000")
    elif profile:
        profile_headers = ["Metrik", "Değer"]
        ws_profile.append(profile_headers)
        for col_idx in range(1, len(profile_headers) + 1):
            cell = ws_profile.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        legacy = profile.get("legacy", {})
        profile_rows = [
            ["Kullanıcı ID", str(profile.get("rest_id", ""))],
            ["Kullanıcı Adı", f"@{legacy.get('screen_name', '')}"],
            ["Görünen Adı", legacy.get("name", "")],
            ["Takipçi Sayısı", legacy.get("followers_count", 0)],
            ["Takip Ettiği Sayısı", legacy.get("friends_count", 0)],
            ["Tweet Sayısı", legacy.get("statuses_count", 0)],
            ["Beğeni Sayısı", legacy.get("favourites_count", 0)],
            ["Doğrulanmış (Verified)", "Evet" if legacy.get("verified") else "Hayır"],
            ["Açıklama (Bio)", legacy.get("description", "")],
            ["Konum", legacy.get("location", "")],
            ["Katılım Tarihi", str(legacy.get("created_at", ""))],
        ]
        for row in profile_rows:
            ws_profile.append(row)
    else:
        ws_profile.append(["Profil bilgisi bulunamadı."])

    # ------------------------------------------------------------------
    # Sheet 2: Takipçiler
    # ------------------------------------------------------------------
    ws_followers = wb.create_sheet(title="Takipçiler")
    follower_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_followers.append(follower_headers)
    for col_idx in range(1, len(follower_headers) + 1):
        cell = ws_followers.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user_entry in followers:
        # Resolve user details from nested GraphQL object
        user_result = get_nested(user_entry, ["content", "itemContent", "user_results", "result"]) or {}
        legacy = user_result.get("legacy", {})
        ws_followers.append([
            str(user_result.get("rest_id", "")),
            f"@{legacy.get('screen_name', '')}" if legacy.get('screen_name') else "",
            legacy.get("name", ""),
            legacy.get("followers_count", 0),
            legacy.get("friends_count", 0),
            "Evet" if legacy.get("verified") else "Hayır",
            legacy.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Takip Edilenler
    # ------------------------------------------------------------------
    ws_following = wb.create_sheet(title="Takip Edilenler")
    following_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_following.append(following_headers)
    for col_idx in range(1, len(following_headers) + 1):
        cell = ws_following.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user_entry in following:
        user_result = get_nested(user_entry, ["content", "itemContent", "user_results", "result"]) or {}
        legacy = user_result.get("legacy", {})
        ws_following.append([
            str(user_result.get("rest_id", "")),
            f"@{legacy.get('screen_name', '')}" if legacy.get('screen_name') else "",
            legacy.get("name", ""),
            legacy.get("followers_count", 0),
            legacy.get("friends_count", 0),
            "Evet" if legacy.get("verified") else "Hayır",
            legacy.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 4: Zaman Tüneli Tweetleri
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Zaman Tüneli Tweetleri")
    ws_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S.", "Görüntülenme"])
    for col_idx in range(1, 8):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t_entry in tweets:
        tweet_res = get_nested(t_entry, ["content", "itemContent", "tweet_results", "result"]) or {}
        legacy = tweet_res.get("legacy", {})
        views = get_nested(tweet_res, ["views", "count"], 0)
        ws_tweets.append([
            str(tweet_res.get("rest_id", "")),
            str(legacy.get("created_at", "")),
            legacy.get("full_text", ""),
            legacy.get("favorite_count", 0),
            legacy.get("retweet_count", 0),
            legacy.get("reply_count", 0),
            str(views)
        ])

    # ------------------------------------------------------------------
    # Sheet 5: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_search = wb.create_sheet(title="Tweet Arama Sonuçları")
    ws_search.append(["Tweet ID", "Yazar", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S."])
    for col_idx in range(1, 8):
        cell = ws_search.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t_entry in search_tweets:
        tweet_res = get_nested(t_entry, ["content", "itemContent", "tweet_results", "result"]) or {}
        legacy = tweet_res.get("legacy", {})
        author_res = get_nested(tweet_res, ["core", "user_results", "result", "legacy"]) or {}
        username = author_res.get("screen_name", "")
        ws_search.append([
            str(tweet_res.get("rest_id", "")),
            f"@{username}" if username else "",
            str(legacy.get("created_at", "")),
            legacy.get("full_text", ""),
            legacy.get("favorite_count", 0),
            legacy.get("retweet_count", 0),
            legacy.get("reply_count", 0)
        ])

    # Column width optimization
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu kaydedildi: {file_path}")


def scrape_data():
    """
    Orchestrates the scraping with TweeterPy.
    """
    print("\n" + "="*50)
    print("🔑 TWEETERPY CLIENT INITIALIZATION")
    print("="*50)
    print(f"[*] Initializing TweeterPy client...")
    
    profile_data = None
    followers_list = []
    following_list = []
    tweets_list = []
    search_list = []
    error_msg = None

    try:
        # Initialize
        t = TweeterPy()
        print("[+] Session generated. Setting auth token...")
        t.generate_session(auth_token=AUTH_TOKEN)
        print("[+] Auth token cookie loaded.")

        target_user = "XDevelopers"
        query = "ChatGPT lang:tr"

        # 1. Fetch User Data
        print(f"\n[*] @{target_user} profil bilgileri çekiliyor...")
        profile_res = t.get_user_data(target_user)
        if profile_res:
            profile_data = profile_res
            user_id = profile_res.get("rest_id")
            print(f"  - Bulundu: {get_nested(profile_res, ['legacy', 'name'])} (@{get_nested(profile_res, ['legacy', 'screen_name'])})")

            # 2. Fetch Followers
            print(f"[*] @{target_user} takipçileri çekiliyor (limit: 10)...")
            followers_res = t.get_friends(user_id, follower=True, total=10)
            followers_list = followers_res.get("data", [])
            print(f"  - {len(followers_list)} takipçi çekildi.")

            # 3. Fetch Following
            print(f"[*] @{target_user} takip edilen hesaplar çekiliyor (limit: 10)...")
            following_res = t.get_friends(user_id, following=True, total=10)
            following_list = following_res.get("data", [])
            print(f"  - {len(following_list)} takip edilen hesap çekildi.")

            # 4. Fetch User Tweets
            print(f"[*] @{target_user} zaman tüneli tweetleri çekiliyor (limit: 10)...")
            tweets_res = t.get_user_tweets(user_id, total=10)
            tweets_list = tweets_res.get("data", [])
            print(f"  - {len(tweets_list)} tweet çekildi.")

        # 5. Search Tweets
        print(f"\n[*] '{query}' araması yapılıyor (limit: 15)...")
        search_res = t.search(query, total=15)
        search_list = search_res.get("data", [])
        print(f"  - {len(search_list)} tweet bulundu.")

    except Exception as e:
        error_msg = f"Hata Sınıfı: {e.__class__.__name__} | Detay: {str(e)}"
        print(f"\n[-] TWEETERPY ÇALIŞMA ZAMANI HATASI: {error_msg}")
        print("[!] Not: TweeterPy reverse-engineering kullandığından X güncellemelerinde çökebilir.")

    # Save output to Excel
    create_excel_report(
        file_path="tweeterpy/tweeterpy_results.xlsx",
        profile=profile_data,
        followers=followers_list,
        following=following_list,
        tweets=tweets_list,
        search_tweets=search_list,
        error_message=error_msg
    )


if __name__ == "__main__":
    scrape_data()
