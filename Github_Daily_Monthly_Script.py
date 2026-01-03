import requests
import pandas as pd
from datetime import datetime, timezone
import os
import re
import time # Import the time module

# -----------------------------
# CONFIG
# -----------------------------
GITHUB_TOKEN = os.getenv("GITHUB_TOKEN")
if not GITHUB_TOKEN:
    raise ValueError("Please set GITHUB_TOKEN environment variable")

HEADERS = {"Authorization": f"bearer {GITHUB_TOKEN}"}
GRAPHQL_URL = "https://api.github.com/graphql"

INPUT_FILE = "github_profile_urls.csv"
OUTPUT_FOLDER = "Daily_Monthly_Data"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# -----------------------------
# FUNCTIONS
# -----------------------------
def make_graphql_request(query, variables, retries=3, delay=5):
    """
    A robust function to make a GraphQL request with retries.
    """
    for attempt in range(retries):
        try:
            response = requests.post(
                GRAPHQL_URL,
                json={"query": query, "variables": variables},
                headers=HEADERS,
                timeout=30 # Add a timeout
            )
            response.raise_for_status()
            data = response.json()
            if "errors" in data:
                # Check for rate limit error specifically
                if any("RATE_LIMITED" in e.get('type', '') for e in data["errors"]):
                    print("  ⚠️ Rate limited by GitHub. Waiting for 60 seconds...")
                    time.sleep(60)
                    continue # This will trigger a retry
                raise Exception(f"GraphQL errors: {data['errors']}")
            return data
        except (requests.exceptions.ConnectionError, requests.exceptions.ReadTimeout) as e:
            if attempt < retries - 1:
                print(f"  ⚠️ Connection error: {e}. Retrying in {delay} seconds... (Attempt {attempt + 1}/{retries})")
                time.sleep(delay)
            else:
                print(f"  ❌ Failed after {retries} attempts.")
                raise e

def fetch_profile(username):
    """Fetch user profile info via GraphQL, including social accounts."""
    query = """
    query($login: String!) {
      user(login: $login) {
        login, name, bio, company, location, websiteUrl, email, createdAt
        socialAccounts(first: 10) { nodes { provider, displayName, url } }
      }
    }
    """
    data = make_graphql_request(query, {"login": username})
    return data["data"]["user"]

def fetch_contributions(username, from_date, to_date):
    """Fetch daily contributions"""
    query = """
    query($login: String!, $from: DateTime!, $to: DateTime!) {
      user(login: $login) {
        contributionsCollection(from: $from, to: $to) {
          contributionCalendar { weeks { contributionDays { date, contributionCount } } }
        }
      }
    }
    """
    variables = {"login": username, "from": from_date, "to": to_date}
    data = make_graphql_request(query, variables)
    weeks = data["data"]["user"]["contributionsCollection"]["contributionCalendar"]["weeks"]
    rows = []
    for w in weeks:
        for d in w["contributionDays"]:
            rows.append({"date": d["date"], "contributions": d["contributionCount"]})
    return pd.DataFrame(rows)

# --- Other functions (extract_username, find_linkedin_url) remain the same ---
def extract_username(url):
    return url.rstrip("/").split("/")[-1]

def find_linkedin_url(profile_data):
    socials = profile_data.get('socialAccounts', {}).get('nodes', [])
    for account in socials:
        if account['provider'] == 'LINKEDIN':
            return account['url']
    linkedin_pattern = r'https?://(?:www\.)?linkedin\.com/(?:in|company)/[a-zA-Z0-9_-]+/?'
    website_url = profile_data.get('websiteUrl') or ''
    if match := re.search(linkedin_pattern, website_url):
        return match.group(0)
    bio = profile_data.get('bio') or ''
    if match := re.search(linkedin_pattern, bio):
        return match.group(0)
    return None

# -----------------------------
# MAIN PROCESS
# -----------------------------
df_input = pd.read_csv(INPUT_FILE)
all_daily, all_monthly = [], []
to_date = datetime.now(timezone.utc).isoformat()
from_date = datetime.now(timezone.utc).replace(year=datetime.now(timezone.utc).year - 1).isoformat()

for index, row in df_input.iterrows():
    url = row["github_url"]
    username = extract_username(url)
    
    print(f"[{index + 1}/{len(df_input)}] Processing user: {username}...")
    
    try:
        profile = fetch_profile(username)
        linkedin_url = find_linkedin_url(profile)
        profile['linkedinUrl'] = linkedin_url

        df_commits = fetch_contributions(username, from_date, to_date)
        df_commits["date"] = pd.to_datetime(df_commits["date"])

        for k, v in profile.items():
            if k != 'socialAccounts':
                 df_commits[k] = v
        for col in df_input.columns:
            df_commits[col] = row[col]
        all_daily.append(df_commits)
        
        df_monthly = df_commits.groupby(df_commits["date"].dt.to_period("M"))["contributions"].sum().reset_index()
        df_monthly["date"] = df_monthly["date"].dt.to_timestamp()
        for k, v in profile.items():
            if k != 'socialAccounts':
                df_monthly[k] = v
        for col in df_input.columns:
            df_monthly[col] = row[col]
        all_monthly.append(df_monthly)

    except Exception as e:
        print(f"  ❌ Could not process user {username}. Error: {e}")

    # --- KEY CHANGE: Add a delay between processing each user ---
    time.sleep(2) # Pause for 2 seconds before the next user

# Combine and save
df_all_daily = pd.concat(all_daily, ignore_index=True)
df_all_monthly = pd.concat(all_monthly, ignore_index=True)

daily_path = os.path.join(OUTPUT_FOLDER, "user_daily_contribution.xlsx")
monthly_path = os.path.join(OUTPUT_FOLDER, "user_monthly_contribution.xlsx")

df_all_daily.to_excel(daily_path, index=False)
df_all_monthly.to_excel(monthly_path, index=False)

print(f"\n✅ Saved daily data to: {daily_path}")
print(f"✅ Saved monthly data to: {monthly_path}")