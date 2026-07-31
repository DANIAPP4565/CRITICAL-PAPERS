# MedEvidence Critic AI

Prototipo Streamlit de lectura crítica de papers médicos con:

- carga de PDF, TXT, Markdown y DOCX;
- detección del diseño del estudio;
- selección de guía de reporte y herramienta de riesgo de sesgo;
- PICO/PECO preliminar editable y priorización de desenlaces en escala 1-9;
- trazabilidad mediante fragmentos textuales;
- calculadoras de intervención, diagnóstico y resultados continuos;
- análisis narrativo opcional con OpenAI Responses API;
- informe Markdown/PDF con trazabilidad;
- biblioteca local SQLite.

## Ejecución local

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
# source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Cloud

Suba al repositorio:

- `app.py`
- `requirements.txt`
- `base_conocimiento.txt`

La base SQLite se guarda localmente y puede no persistir entre reinicios del contenedor. Para producción, sustituirla por PostgreSQL y almacenamiento de objetos.

## IA opcional

Configure en Streamlit Secrets o variable de entorno:

```toml
OPENAI_API_KEY = "..."
OPENAI_MODEL = "gpt-5"
```

La llamada utiliza `store=False`. Aun así, el contenido sale de la infraestructura local, por lo que no deben cargarse datos identificatorios de pacientes.

## Alcance clínico

La app apoya la lectura crítica. No reemplaza la revisión humana, las guías clínicas vigentes, una revisión sistemática formal ni la valoración por dos revisores.
