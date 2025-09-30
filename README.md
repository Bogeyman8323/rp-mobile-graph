
# RP Set Logger — Mobile + OneDrive/SharePoint (Streamlit + Graph)

## What this is
A mobile-friendly Streamlit app that authenticates with Microsoft using **MSAL**, opens your Excel tracker directly from **OneDrive or SharePoint**, lets you log sets on your phone, and saves the workbook back to the same cloud location.

## Setup (Azure App Registration)
1. Go to Entra ID (Azure AD) > App registrations > **New registration**.
2. Set **Redirect URI** to your Streamlit Cloud URL (e.g., `https://<your-app>.streamlit.app`).
3. Under **Certificates & secrets**, create a **Client secret**.
4. Under **API permissions** add **Microsoft Graph** delegated:
   - `User.Read`
   - `offline_access`
   - `Files.ReadWrite`
   - `Sites.ReadWrite.All` (for SharePoint libraries)
   Grant admin consent if required by your org's policy.

## Configure secrets in Streamlit Cloud
Copy `.streamlit/secrets.example.toml` content into the **App > Settings > Secrets** panel. Fill your `authority`, `client_id`, `client_secret`, and `redirect_uri`.

## Run locally
```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run streamlit_mobile_app_graph.py
```

## Deploy
Push this folder to GitHub and deploy on Streamlit Cloud. Set **Main file path** to `streamlit_mobile_app_graph.py`.
