# graph_auth.py
import time
import msal
import streamlit as st

CACHE_KEY = "_msal_cache"
APP_KEY = "_msal_app"
TOKEN_KEY = "_msal_token"
ACCOUNT_KEY = "_msal_account"


def _get_cache():
    cache = st.session_state.get(CACHE_KEY)
    if cache is None:
        cache = msal.SerializableTokenCache()
        st.session_state[CACHE_KEY] = cache
    return cache


def _build_app():
    app = st.session_state.get(APP_KEY)
    if app is not None:
        return app
    conf = st.secrets["azure"]
    cache = _get_cache()
    app = msal.ConfidentialClientApplication(
        client_id=conf["client_id"],
        client_credential=conf["client_secret"],
        authority=conf["authority"],
        token_cache=cache,
    )
    st.session_state[APP_KEY] = app
    return app


def build_auth_url(state: str):
    conf = st.secrets["azure"]
    app = _build_app()
    return app.get_authorization_request_url(
        scopes=list(conf["scopes"]),
        redirect_uri=conf["redirect_uri"],
        state=state,
        prompt="select_account",
    )


def acquire_token_by_auth_code():
    conf = st.secrets["azure"]
    app = _build_app()
    params = st.query_params.to_dict() if hasattr(st, 'query_params') else st.experimental_get_query_params()
    code = params.get("code")
    if isinstance(code, list):
        code = code[0]
    if not code:
        return None
    result = app.acquire_token_by_authorization_code(
        code,
        scopes=list(conf["scopes"]),
        redirect_uri=conf["redirect_uri"],
    )
    if "access_token" in result:
        st.session_state[TOKEN_KEY] = result
        accounts = app.get_accounts()
        st.session_state[ACCOUNT_KEY] = accounts[0] if accounts else None
        return result
    else:
        st.error(result.get("error_description", "Auth error"))
        return None


def get_token_silent():
    conf = st.secrets["azure"]
    app = _build_app()
    account = st.session_state.get(ACCOUNT_KEY)
    if account:
        token = app.acquire_token_silent(scopes=list(conf["scopes"]), account=account)
        if token and "access_token" in token:
            st.session_state[TOKEN_KEY] = token
            return token
    return None


def ensure_token():
    token = st.session_state.get(TOKEN_KEY)
    if token and token.get("expires_in", 0) > 60:
        return token
    # try silent refresh
    token = get_token_silent()
    if token:
        return token
    # try code exchange if present
    token = acquire_token_by_auth_code()
    return token


def sign_out():
    # Clear cache and session
    st.session_state.pop(CACHE_KEY, None)
    st.session_state.pop(APP_KEY, None)
    st.session_state.pop(TOKEN_KEY, None)
    st.session_state.pop(ACCOUNT_KEY, None)
