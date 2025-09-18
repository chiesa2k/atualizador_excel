import requests
import msal
import sys

# --- CONFIGURAÇÃO - PREENCHA AS 3 PRIMEIRAS LINHAS ---
TENANT_ID = "168e8799-d680-4bf0-8fe0-8b5f46b7064b"
CLIENT_ID = "fd60dca5-59c8-4c66-abea-66fea1f7c4f1"
CLIENT_SECRET = "VvV8Q~gSGhlqkBfFnxFuqWOv8QRVoioo7AhGwdq_"

# --- IDs do Power BI (JÁ PREENCHIDOS) ---
# Usando o "Meu Workspace", então o GROUP_ID fica vazio.
GROUP_ID = ""
DATASET_ID = "99f19c1b-3c5e-4c28-8cb5-fcd6bf3aea83" # ID que você encontrou.

# --- LÓGICA DO SCRIPT ---
authority_url = f"https://login.microsoftonline.com/{TENANT_ID}"
scope = ["https://analysis.windows.net/powerbi/api/.default"]

# Constrói a URL da API dinamicamente
if GROUP_ID:
    api_url = f"https://api.powerbi.com/v1.0/myorg/groups/{GROUP_ID}/datasets/{DATASET_ID}/refreshes"
else:
    api_url = f"https://api.powerbi.com/v1.0/myorg/datasets/{DATASET_ID}/refreshes"

app = msal.ConfidentialClientApplication(CLIENT_ID, authority=authority_url, client_credential=CLIENT_SECRET)
result = app.acquire_token_for_client(scopes=scope)

if "access_token" in result:
    access_token = result['access_token']
    headers = {'Authorization': f'Bearer {access_token}'}
    
    print("Token de acesso obtido. Enviando solicitação de atualização para o Power BI...")
    response = requests.post(api_url, headers=headers)
    
    if response.status_code == 202:
        print("SUCESSO: A solicitação de atualização do Power BI foi enviada com êxito!")
        sys.exit(0)
    else:
        print(f"ERRO: Falha ao solicitar a atualização.")
        print(f"URL: {api_url}")
        print(f"Status: {response.status_code}")
        print(f"Resposta: {response.text}")
        sys.exit(1)
else:
    print("ERRO CRÍTICO: Falha ao obter o token de acesso.")
    print(result.get("error"))
    print(result.get("error_description"))
    sys.exit(1)