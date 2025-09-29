import requests
import json
import msal
import os

# ==== CONFIG ====
CLIENT_ID = "03212692-a1a8-475a-9ea0-43f6c551fcdf"
TENANT_ID = "common"  # Use "common" for personal Microsoft accounts
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["Files.ReadWrite"]
TOKEN_FILE = "personal_token.json"

# ==== AUTH ====
def load_token():
    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, "r") as f:
            return json.load(f)
    return None

def save_token(token_data):
    with open(TOKEN_FILE, "w") as f:
        json.dump(token_data, f)

def get_access_token():
    token_data = load_token()
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

    # First run → interactive login
    if not token_data:
        result = app.acquire_token_interactive(scopes=SCOPES)
        if "access_token" not in result:
            raise Exception("Login failed")
        save_token(result)
        return result["access_token"]

    # Try refresh token
    result = app.acquire_token_by_refresh_token(token_data["refresh_token"], SCOPES)
    if "access_token" in result:
        save_token(result)
        return result["access_token"]

    # If refresh failed → interactive login again
    print("Refresh token expired, please log in again...")
    result = app.acquire_token_interactive(scopes=SCOPES)
    save_token(result)
    return result["access_token"]

def refresh_token_if_needed(headers, app):
    """Check if token is expired and refresh if needed"""
    try:
        # Try a simple API call to test token validity
        test_url = "https://graph.microsoft.com/v1.0/me"
        resp = requests.get(test_url, headers=headers)
        
        if resp.status_code == 401:
            print("🔄 Token expired, refreshing...")
            token_data = load_token()
            if token_data and "refresh_token" in token_data:
                result = app.acquire_token_by_refresh_token(token_data["refresh_token"], SCOPES)
                if "access_token" in result:
                    save_token(result)
                    new_token = result["access_token"]
                    headers["Authorization"] = f"Bearer {new_token}"
                    print("✅ Token refreshed successfully")
                    return True
                else:
                    print("❌ Failed to refresh token, re-authenticating...")
                    result = app.acquire_token_interactive(scopes=SCOPES)
                    if "access_token" in result:
                        save_token(result)
                        new_token = result["access_token"]
                        headers["Authorization"] = f"Bearer {new_token}"
                        print("✅ Re-authenticated successfully")
                        return True
            else:
                print("❌ No refresh token available, re-authenticating...")
                result = app.acquire_token_interactive(scopes=SCOPES)
                if "access_token" in result:
                    save_token(result)
                    new_token = result["access_token"]
                    headers["Authorization"] = f"Bearer {new_token}"
                    print("✅ Re-authenticated successfully")
                    return True
        
        return False  # Token is still valid
        
    except Exception as e:
        print(f"❌ Error checking token: {str(e)}")
        return False

# ==== GET FOLDER ID (Personal OneDrive) ====
def get_folder_id(folder_path, headers):
    """Navigate down the folder_path to get its item ID for Personal OneDrive"""
    if folder_path == "/":
        return "root"

    parts = folder_path.strip("/").split("/")
    folder_id = "root"
    
    for part in parts:
        # Use the personal OneDrive API endpoint
        url = f"https://graph.microsoft.com/v1.0/me/drive/items/{folder_id}/children"
        resp = requests.get(url, headers=headers)
        
        if resp.status_code != 200:
            print(f"❌ Error accessing folder '{part}': {resp.status_code}")
            print(f"Response: {resp.text}")
            raise Exception(f"Failed to access folder '{part}'")
            
        items = resp.json().get("value", [])
        match = next((item for item in items if item["name"].lower() == part.lower()), None)
        
        if not match:
            print(f"❌ Folder '{part}' not found in path {folder_path}")
            print(f"Available items: {[item['name'] for item in items[:10]]}")
            raise Exception(f"Folder '{part}' not found in path {folder_path}")
            
        folder_id = match["id"]
        print(f"✅ Found folder '{part}' with ID: {folder_id}")
        
    return folder_id

# ==== DELETE DOTFILES IN FOLDER (RECURSIVE) ====
def delete_dotfiles_in_folder_recursive(folder_path, headers, deleted_count=0, depth=0, app=None):
    """Recursively scan folder and all subfolders for dotfiles"""
    indent = "  " * depth
    print(f"{indent}🔍 Scanning folder: {folder_path}")
    
    try:
        # Get the folder ID
        folder_id = get_folder_id(folder_path, headers)
        print(f"{indent}✅ Using folder ID: {folder_id}")

        # Get items in that folder
        url = f"https://graph.microsoft.com/v1.0/me/drive/items/{folder_id}/children"
        
        while url:
            print(f"{indent}📂 Fetching items from: {url}")
            
            # Check and refresh token if needed before making API calls
            if app:
                refresh_token_if_needed(headers, app)
            
            resp = requests.get(url, headers=headers)
            
            if resp.status_code == 401:
                print(f"{indent}🔄 Token expired during operation, refreshing...")
                if app:
                    refresh_token_if_needed(headers, app)
                    # Retry the request with new token
                    resp = requests.get(url, headers=headers)
            
            if resp.status_code != 200:
                print(f"{indent}❌ Error fetching items: {resp.status_code}")
                print(f"{indent}Response: {resp.text}")
                break
                
            data = resp.json()
            items = data.get("value", [])
            print(f"{indent}📋 Found {len(items)} items in current page")

            for item in items:
                name = item["name"]
                item_type = "folder" if "folder" in item else "file"
                
                print(f"{indent}   📄 {name} ({item_type})")

                if name.startswith("."):
                    # Check and refresh token if needed before deletion
                    if app:
                        refresh_token_if_needed(headers, app)
                    
                    # Automatically delete dotfiles without asking
                    file_id = item["id"]
                    del_url = f"https://graph.microsoft.com/v1.0/me/drive/items/{file_id}"
                    del_resp = requests.delete(del_url, headers=headers)
                    
                    if del_resp.status_code == 204:
                        print(f"{indent}🗑️  ✅ Automatically deleted {name}")
                        deleted_count += 1
                    elif del_resp.status_code == 401:
                        print(f"{indent}🔄 Token expired during deletion, refreshing...")
                        if app:
                            refresh_token_if_needed(headers, app)
                            # Retry deletion with new token
                            del_resp = requests.delete(del_url, headers=headers)
                            if del_resp.status_code == 204:
                                print(f"{indent}🗑️  ✅ Automatically deleted {name} (after token refresh)")
                                deleted_count += 1
                            else:
                                print(f"{indent}❌ Failed to delete {name} after token refresh: {del_resp.status_code}")
                    else:
                        print(f"{indent}❌ Failed to delete {name}: {del_resp.status_code}")
                        print(f"{indent}Response: {del_resp.text}")
                
                # If it's a folder, recursively scan it
                elif "folder" in item:
                    print(f"{indent}   📁 Recursively scanning subfolder: {name}")
                    subfolder_path = f"{folder_path}/{name}" if folder_path != "/" else f"/{name}"
                    deleted_count = delete_dotfiles_in_folder_recursive(subfolder_path, headers, deleted_count, depth + 1, app)

            url = data.get("@odata.nextLink")  # Pagination
            if url:
                print(f"{indent}📄 Moving to next page...")

        return deleted_count
        
    except Exception as e:
        print(f"{indent}❌ Error scanning folder {folder_path}: {str(e)}")
        return deleted_count

def delete_dotfiles_in_folder(folder_path):
    """Main function to delete dotfiles in folder and all subfolders"""
    print(f"🔍 Starting recursive scan of folder: {folder_path}")
    
    try:
        token = get_access_token()
        headers = {"Authorization": f"Bearer {token}"}
        print("✅ Got access token")

        # Create MSAL app instance for token refresh
        app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

        # Start recursive scanning with app instance for token refresh
        deleted_count = delete_dotfiles_in_folder_recursive(folder_path, headers, app=app)
        
        print(f"\n🎉 Recursive scan completed! Deleted {deleted_count} dotfiles total.")
        
    except Exception as e:
        print(f"❌ Error: {str(e)}")
        raise

# ==== MAIN ====
if __name__ == "__main__":
    print("🧹 Personal OneDrive Dotfile Cleaner (AUTOMATIC)")
    print("=" * 50)
    print("⚠️  WARNING: This script will automatically delete ALL dotfiles")
    print("   (files starting with '.') without asking for confirmation!")
    print("   Make sure you want to delete these files before proceeding.")
    print("=" * 50)
    
    try:
        folder_path = input("Enter the folder path in OneDrive (e.g. /Documents, /Pictures, or /): ").strip()
        if not folder_path:
            folder_path = "/"
            
        # Final confirmation before starting automatic deletion
        confirm = input(f"\n🚨 Are you sure you want to automatically delete ALL dotfiles in '{folder_path}' and all subfolders? (yes/no): ").strip().lower()
        if confirm != "yes":
            print("❌ Operation cancelled. No files were deleted.")
            exit()
            
        print(f"🎯 Target folder: {folder_path}")
        print("🚀 Starting automatic deletion process...")
        delete_dotfiles_in_folder(folder_path)
        
    except KeyboardInterrupt:
        print("\n\n⏹️  Operation cancelled by user.")
    except Exception as e:
        print(f"\n❌ Script failed: {str(e)}")
        print("Please check your OneDrive folder structure and try again.")
