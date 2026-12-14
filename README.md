# Cronograma Plan de Supervisión 2027

Aplicación web en Streamlit para visualizar y administrar el cronograma de supervisión.

## Ejecutar localmente

```powershell
python -m pip install -r requirements.txt
$env:ADMIN_TOKEN = "TU_CLAVE_ADMINISTRADOR"
python -m streamlit run gantt.py
```

Abrir `http://localhost:8501/` para la vista de visor.

Abrir `http://localhost:8501/?modo=admin&clave=TU_CLAVE_ADMINISTRADOR` para la vista de administrador.

## Publicación en Streamlit Community Cloud

1. Crear el repositorio en GitHub.
2. Conectar el repositorio desde Streamlit Community Cloud.
3. Seleccionar `gantt.py` como archivo principal.
4. En Google Cloud, habilitar Google Sheets API, crear una cuenta de servicio y compartir la hoja con su correo como editor.
5. En **Settings > Secrets** de Streamlit Cloud, pegar las credenciales JSON de la cuenta de servicio bajo la sección `gcp_service_account`:

```toml
ADMIN_TOKEN = "TU_CLAVE_ADMINISTRADOR"

[gcp_service_account]
type = "service_account"
project_id = "..."
private_key_id = "..."
private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
client_email = "..."
client_id = "..."
auth_uri = "https://accounts.google.com/o/oauth2/auth"
token_uri = "https://oauth2.googleapis.com/token"
auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
client_x509_cert_url = "..."
```

La app crea una pestaña `Avances_Gantt` en la hoja configurada y guarda allí `Codigo`, `Avance` y `Estado`. No subas las credenciales al repositorio ni las compartas por chat.

Los visores deben recargar la página para consultar los últimos cambios guardados.
