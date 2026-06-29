"""
Scweet - X (Twitter) GraphQL Wrapper Full Example & Excel Exporter
This script demonstrates how to programmatically use Scweet to:
1. Initialize the Scweet client with an auth_token.
2. Fetch target user profile metadata, followers, and following list.
3. Fetch recent timeline tweets of a user.
4. Search tweets by query.
5. Export all collected data into a styled, multi-sheet Excel file.

Requirements:
- Python 3.10+
- Scweet library (pip install Scweet)
- openpyxl library (pip install openpyxl)
"""
from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from Scweet import Scweet

# Load auth_token from environment or fallback to user's verified token
AUTH_TOKEN = os.environ.get("X_AUTH_TOKEN", "1841848e8fc4d4b617adb10ff00e78e347fe3d6f")


def create_excel_report(
    file_path: str | Path,
    profile: dict[str, Any] | None,
    followers: list[dict[str, Any]],
    following: list[dict[str, Any]],
    profile_tweets: list[dict[str, Any]],
    search_tweets: list[dict[str, Any]],
) -> None:
    """
    Exports all collected Scweet data to a single Excel file with multiple sheets.
    Applies professional styling and auto-fits columns.
    """
    wb = openpyxl.Workbook()
    # Remove default sheet
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Profil Detayları
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Profil Detayları")
    ws_profile.append(["X Profil Analiz Raporu (Scweet)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([]) # Empty row

    if profile:
        profile_headers = ["Metrik", "Değer"]
        ws_profile.append(profile_headers)
        for col_idx in range(1, len(profile_headers) + 1):
            cell = ws_profile.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        profile_rows = [
            ["Kullanıcı ID", str(profile.get("user_id", ""))],
            ["Kullanıcı Adı", f"@{profile.get('username', '')}"],
            ["Görünen Adı", profile.get("name", "")],
            ["Takipçi Sayısı", profile.get("followers_count", 0)],
            ["Takip Ettiği Sayısı", profile.get("following_count", 0)],
            ["Tweet Sayısı", profile.get("statuses_count", 0)],
            ["Beğeni Sayısı", profile.get("favourites_count", 0)],
            ["Medya Sayısı", profile.get("media_count", 0)],
            ["Doğrulanmış (Verified)", "Evet" if profile.get("verified") else "Hayır"],
            ["Mavi Tik (Blue)", "Evet" if profile.get("blue_verified") else "Hayır"],
            ["Açıklama (Bio)", profile.get("description", "")],
            ["Konum", profile.get("location", "")],
            ["Katılım Tarihi", str(profile.get("created_at", ""))],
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

    for user in followers:
        ws_followers.append([
            str(user.get("user_id", "")),
            f"@{user.get('username', '')}",
            user.get("name", ""),
            user.get("followers_count", 0),
            user.get("following_count", 0),
            "Evet" if user.get("verified") or user.get("blue_verified") else "Hayır",
            user.get("description", "")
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

    for user in following:
        ws_following.append([
            str(user.get("user_id", "")),
            f"@{user.get('username', '')}",
            user.get("name", ""),
            user.get("followers_count", 0),
            user.get("following_count", 0),
            "Evet" if user.get("verified") or user.get("blue_verified") else "Hayır",
            user.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 4: Profil Tweetleri
    # ------------------------------------------------------------------
    ws_prof_tweets = wb.create_sheet(title="Profil Tweetleri")
    ws_prof_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S."])
    for col_idx in range(1, 7):
        cell = ws_prof_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in profile_tweets:
        ws_prof_tweets.append([
            str(t.get("tweet_id", "")),
            str(t.get("timestamp", "")),
            t.get("text", ""),
            t.get("likes", 0),
            t.get("retweets", 0),
            t.get("comments", 0)
        ])

    # ------------------------------------------------------------------
    # Sheet 5: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Tweet Arama Sonuçları")
    tweet_headers = ["Tweet ID", "Yazar", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S.", "Bağlantı"]
    ws_tweets.append(tweet_headers)
    for col_idx in range(1, len(tweet_headers) + 1):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in search_tweets:
        user_dict = t.get("user") or {}
        username = user_dict.get("screen_name") or ""
        ws_tweets.append([
            str(t.get("tweet_id", "")),
            f"@{username}" if username else "",
            str(t.get("timestamp", "")),
            t.get("text", ""),
            t.get("likes", 0),
            t.get("retweets", 0),
            t.get("comments", 0),
            t.get("tweet_url", "")
        ])

    # Column autofit styling for all sheets
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save Excel report
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Scweet Excel raporu başarıyla kaydedildi: {file_path}")


def run_scraping():
    """
    Orchestrates the Scweet scraping process.
    """
    if not AUTH_TOKEN:
        print("[!] HATA: X_AUTH_TOKEN bulunamadı. Lütfen auth_token tanımlayın.")
        return

    print("\n" + "="*50)
    print("🔑 SCWEET CLIENT INITIALIZATION")
    print("="*50)
    print(f"[*] Initializing Scweet client with token: {AUTH_TOKEN[:8]}...{AUTH_TOKEN[-8:]}")
    
    # Initialize the Scweet client
    s = Scweet(auth_token=AUTH_TOKEN)
    print("[+] Scweet client initialized successfully.")
    print("="*50 + "\n")

    target_user = "XDevelopers"
    query = "ChatGPT lang:tr"

    # 1. Fetch User Profile Info
    print(f"[*] @{target_user} için profil bilgileri çekiliyor...")
    profile_data = None
    try:
        profiles = s.get_user_info([target_user])
        if profiles:
            profile_data = profiles[0]
            print(f"  - Bulundu: {profile_data.get('name')} (@{profile_data.get('username')})")
            print(f"  - Takipçi: {profile_data.get('followers_count')} | Takip Edilen: {profile_data.get('following_count')}")
    except Exception as e:
        print(f"[-] Profil bilgileri çekilirken hata: {e}")

    # 2. Fetch Followers
    print(f"\n[*] @{target_user} takipçileri çekiliyor (limit: 10)...")
    followers_list = []
    try:
        followers_list = s.get_followers([target_user], limit=10)
        print(f"  - {len(followers_list)} takipçi çekildi.")
    except Exception as e:
        print(f"[-] Takipçiler çekilirken hata: {e}")

    # 3. Fetch Following
    print(f"\n[*] @{target_user} takip ettiği hesaplar çekiliyor (limit: 10)...")
    following_list = []
    try:
        following_list = s.get_following([target_user], limit=10)
        print(f"  - {len(following_list)} takip edilen hesap çekildi.")
    except Exception as e:
        print(f"[-] Takip edilenler çekilirken hata: {e}")

    # 4. Fetch User Timeline Tweets
    print(f"\n[*] @{target_user} hesabının timeline tweetleri çekiliyor (limit: 10)...")
    profile_tweets = []
    try:
        profile_tweets = s.get_profile_tweets([target_user], limit=10)
        print(f"  - {len(profile_tweets)} tweet çekildi.")
    except Exception as e:
        print(f"[-] Profil tweetleri çekilirken hata: {e}")

    # 5. Search Tweets
    print(f"\n[*] '{query}' araması yapılıyor (limit: 15)...")
    search_tweets = []
    try:
        search_tweets = s.search(query, limit=15)
        print(f"  - {len(search_tweets)} tweet bulundu.")
    except Exception as e:
        print(f"[-] Arama sorgusu çalıştırılırken hata: {e}")

    # Export to Excel
    output_file = "scweet/scweet_results.xlsx"
    create_excel_report(
        file_path=output_file,
        profile=profile_data,
        followers=followers_list,
        following=following_list,
        profile_tweets=profile_tweets,
        search_tweets=search_tweets
    )


if __name__ == "__main__":
    run_scraping()
