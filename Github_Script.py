import requests
import pandas as pd
from datetime import datetime
from textblob import TextBlob
import time
import os
import csv
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ----------------------------
# Configuration
# ----------------------------
GITHUB_TOKEN = os.getenv("GITHUB_TOKEN")
if not GITHUB_TOKEN:
    raise ValueError("Please set GITHUB_TOKEN environment variable")

HEADERS = {"Authorization": f"token {GITHUB_TOKEN}"}
OUTPUT_FOLDER = "TASK"
EXCEL_CELL_CHAR_LIMIT = 32700 # A safe character limit for a single Excel cell

# Make sure folder exists
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# List of GitHub profile URLs
profile_urls = [
"https://github.com/insujang",
"https://github.com/glennmatthews",
"https://github.com/GenPage",

]

# ----------------------------
# Enhanced Helper Functions with Retries
# ----------------------------

def create_session_with_retries():
    """Creates a requests session with a robust retry strategy."""
    session = requests.Session()
    retry_strategy = Retry(
        total=3,  # Total number of retries
        status_forcelist=[429, 500, 502, 503, 504],  # Retry on these server errors
        allowed_methods=["HEAD", "GET", "OPTIONS"],
        backoff_factor=1  # Adds a delay between retries (e.g., 1s, 2s, 4s)
    )
    adapter = HTTPAdapter(max_retries=retry_strategy)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session

def github_get(session, url, params=None):
    """Handles GET requests to the GitHub API with rate limit and connection error handling."""
    while True:
        try:
            r = session.get(url, headers=HEADERS, params=params, timeout=15)
            
            if r.status_code == 403 and 'X-RateLimit-Reset' in r.headers:
                reset = int(r.headers['X-RateLimit-Reset'])
                wait = reset - int(time.time()) + 5
                if wait < 0: wait = 5 # ensure minimum wait time
                print(f"Rate limited. Waiting {wait} seconds...")
                time.sleep(wait)
            else:
                r.raise_for_status()  # Raise an exception for bad status codes (4xx or 5xx)
                return r.json()
        except requests.exceptions.RequestException as e:
            # This will catch connection errors, timeouts, etc. handled by the retry adapter
            print(f"A persistent request error occurred: {e}. Failing this operation.")
            raise  # Re-raise the exception to be caught by the main loop's error handler

def analyze_commit_message(message):
    """Analyzes a commit message for length, unique words, and sentiment."""
    if not message: # Handle empty messages
        return 0, 0, 0.0
    length = len(message)
    unique_words = len(set(message.split()))
    sentiment = TextBlob(message).sentiment.polarity
    return length, unique_words, sentiment

# ----------------------------
# Create a single variable description file (once)
# ----------------------------
variable_descriptions = pd.DataFrame([
    {"variable": "commits", "description": "Total number of commits in the month"},
    {"variable": "additions", "description": "Total lines of code added in the month"},
    {"variable": "deletions", "description": "Total lines of code removed in the month"},
    {"variable": "repo", "description": "Repository name"},
    {"variable": "sha", "description": "Commit SHA hash"},
    {"variable": "message", "description": "Commit message text"},
    {"variable": "message_length", "description": "Length of commit message"},
    {"variable": "unique_words", "description": "Number of unique words in commit message"},
    {"variable": "sentiment", "description": "Sentiment polarity of commit message"},
    {"variable": "fork", "description": "Whether repository is a fork"},
    {"variable": "language", "description": "Programming language of the repository"},
    {"variable": "repo_owner", "description": "Owner of the repository"}
])
variable_desc_file = os.path.join(OUTPUT_FOLDER, "Variable_Description.xlsx")
variable_descriptions.to_excel(variable_desc_file, index=False, sheet_name="VariableDescriptions")
print(f"✅ Saved variable descriptions to: {variable_desc_file}")


# ----------------------------
# Main loop to process all profiles
# ----------------------------
for profile_url in profile_urls:
    try:
        USERNAME = profile_url.rstrip("/").split("/")[-1]
        print(f"\n⏳ Processing GitHub profile: {USERNAME}")
        
        # Create a new session for each user
        api_session = create_session_with_retries()

        # --- Step 1: User Info ---
        user_data = github_get(api_session, f"https://api.github.com/users/{USERNAME}")
        df_user = pd.DataFrame([{
            "login": user_data.get("login"), "name": user_data.get("name"),
            "company": user_data.get("company"), "location": user_data.get("location"),
            "bio": user_data.get("bio"), "created_at": user_data.get("created_at"),
            "public_repos": user_data.get("public_repos"),
            "followers": user_data.get("followers"), "following": user_data.get("following")
        }])

        # --- Step 2: Repositories ---
        repos = []
        page = 1
        while True:
            params = {"per_page": 100, "page": page}
            repo_page = github_get(api_session, f"https://api.github.com/users/{USERNAME}/repos", params=params)
            if not repo_page: break
            for r in repo_page:
                repos.append({
                    "name": r["name"], "fork": r["fork"], "language": r["language"],
                    "stargazers_count": r["stargazers_count"], "forks_count": r["forks_count"],
                    "created_at": r["created_at"], "updated_at": r["updated_at"],
                    "size": r["size"], "owner": r["owner"]["login"]
                })
            page += 1
            if len(repo_page) < 100: break
        df_repos = pd.DataFrame(repos)

        # --- Step 3: Commits per Repo ---
        commits_all = []
        if not df_repos.empty:
            for repo in df_repos["name"]:
                try:
                    print(f"Fetching commits for repo: {repo}")
                    page = 1
                    while True:
                        params = {"per_page": 100, "page": page, "author": USERNAME}
                        commit_page = github_get(api_session, f"https://api.github.com/repos/{USERNAME}/{repo}/commits", params=params)
                        if not commit_page: break
                        
                        for c in commit_page:
                            commit = c["commit"]
                            message = commit["message"]
                            date = commit["author"]["date"] if commit["author"] else None

                            # ✨ FIX: Truncate commit message if it exceeds Excel's character limit
                            if message and len(message) > EXCEL_CELL_CHAR_LIMIT:
                                message = message[:EXCEL_CELL_CHAR_LIMIT] + " ... [TRUNCATED DUE TO EXCEL CELL LIMIT]"
                            
                            stats_url = f"https://api.github.com/repos/{USERNAME}/{repo}/commits/{c['sha']}"
                            stats_data = github_get(api_session, stats_url)
                            additions = stats_data["stats"]["additions"]
                            deletions = stats_data["stats"]["deletions"]
                            length, unique_words, sentiment = analyze_commit_message(message)
                            commits_all.append({
                                "repo": repo, "sha": c["sha"], "date": date, "message": message,
                                "additions": additions, "deletions": deletions,
                                "message_length": length, "unique_words": unique_words,
                                "sentiment": sentiment,
                                "repo_owner": df_repos[df_repos["name"]==repo]["owner"].values[0],
                                "fork": df_repos[df_repos["name"]==repo]["fork"].values[0],
                                "language": df_repos[df_repos["name"]==repo]["language"].values[0]
                            })
                        page += 1
                        if len(commit_page) < 100: break
                except Exception as repo_error:
                    print(f"⚠️  Could not process repo '{repo}'. Error: {repo_error}. Skipping.")
                    continue

        df_commits = pd.DataFrame(commits_all)
        if not df_commits.empty:
            df_commits["date"] = pd.to_datetime(df_commits["date"], errors='coerce').dt.tz_localize(None)
        else:
            df_commits["date"] = pd.to_datetime([])


        # --- Step 4 & 5: Aggregation and Datetime Conversion ---
        if not df_commits.empty:
            df_monthly = df_commits.groupby(df_commits["date"].dt.to_period("M")).agg({
                "sha": "count", "additions": "sum", "deletions": "sum"
            }).reset_index().rename(columns={"sha": "commits"})
            df_monthly["date"] = df_monthly["date"].dt.to_timestamp()
        else:
            df_monthly = pd.DataFrame(columns=["date", "commits", "additions", "deletions"])

        if not df_repos.empty:
            df_repos["created_at"] = pd.to_datetime(df_repos["created_at"]).dt.tz_localize(None)
            df_repos["updated_at"] = pd.to_datetime(df_repos["updated_at"]).dt.tz_localize(None)
        if not df_user.empty:
            df_user["created_at"] = pd.to_datetime(df_user["created_at"]).dt.tz_localize(None)

        # --- Step 6: Save to Excel ---
        output_file = os.path.join(OUTPUT_FOLDER, f"{USERNAME}_github_profile.xlsx")
        with pd.ExcelWriter(output_file) as writer:
            df_user.to_excel(writer, index=False, sheet_name="User")
            df_repos.to_excel(writer, index=False, sheet_name="Repositories")
            df_commits.to_excel(writer, index=False, sheet_name="Commits")
            df_monthly.to_excel(writer, index=False, sheet_name="Monthly")
        print(f"✅ Saved Excel for {USERNAME}: {output_file}")

    except Exception as e:
        # This is the master error handler for the main loop
        print(f"❌ Critical error processing {profile_url}: {e}. Logging to failed_users.csv and skipping.")
        
        failed_users_log = os.path.join(OUTPUT_FOLDER, "failed_users.csv")
        file_exists = os.path.isfile(failed_users_log)
        
        with open(failed_users_log, mode='a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            if not file_exists:
                writer.writerow(['timestamp', 'failed_url', 'error_message'])
            timestamp = datetime.now().isoformat()
            error_message = str(e).replace('\n', ' ').replace('\r', '')
            writer.writerow([timestamp, profile_url, error_message])
        continue

print("\n🎉 All GitHub profiles processed successfully!")