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
4. En **Settings > Secrets**, agregar:

```toml
ADMIN_TOKEN = "TU_CLAVE_ADMINISTRADOR"
```
