# 🌳 Sistema Experto: Tableaux Semánticos, Inferencia Lógica y Voz

Aplicación de escritorio en Python (`tkinter`) que analiza reglas escritas o dictadas en español mediante **Lógica Proposicional**, combinando:

1. **Procesamiento de Lenguaje Natural (NLP en español):**
   * Convierte oraciones a Fórmulas Bien Formadas (WFF) usando letras proposicionales (`p, q, r...`) y reutilizando la misma letra cuando se repite la idea.
   * Reconoce negación (`no`, `jamás`, `nunca`), conjunción (`y`, `además`), disyunción (`o`, `u`), implicación (`si ... entonces ...`, `implica`) y bicondicional (`si y solo si`).
2. **Motor de Tableaux Semánticos (Árboles de Refutación):**
   * Aplica reglas **Alfa (lineales)** y **Beta (ramificadas)**, cierra ramas contradictorias (`✕`) y extrae modelos de las ramas abiertas (`◉`).
   * Incluye diagrama jerárquico interactivo en Canvas, tabla de átomos, clasificación de conectores y bitácora explicativa de pasos.
3. **Encadenamiento hacia Adelante (Forward Chaining):**
   * Deduce progresivamente todos los hechos posibles a partir de la base de hechos iniciales (Modus Ponens, Modus Tollens, Bicondicional, Silogismo Disyuntivo y De Morgan), mostrando el orden exacto de disparo de cada regla.
4. **Encadenamiento hacia Atrás (Backward Chaining por Metas):**
   * Dada una meta (ej. `¿voy a trabajar?`, `¿no llueve?`), construye el árbol de submetas y justifica si queda **Demostrada**, **Refutada** o **No demostrable**.
5. **Interfaz de Voz (Micrófono + Lectura en Voz Alta):**
   * Dictado de reglas/hechos y preguntas de metas por micrófono (`SpeechRecognition` en `es-MX`).
   * Lectura de respuestas en voz alta en español mediante SAPI5 (`pywin32`) / `pyttsx3`.
6. **Persistencia automática:**
   * Guarda automáticamente la última sesión y casos personalizados en `tableaux_saved_data.json`.

---

## 📦 Requisitos e Instalación

### 1. Python
* Python **3.11 o superior** (incluye `tkinter` en Windows).

### 2. Instalar librerías necesarias
Abre una terminal en la carpeta del proyecto y ejecuta:

```powershell
pip install -r requirements.txt
```

O de forma manual:

```powershell
pip install SpeechRecognition pyttsx3 sounddevice pywin32
```

*(Nota: en Python 3.11/3.12 también puedes usar `PyAudio`; en Python 3.13/3.14 se usa `sounddevice` automáticamente para evitar compilar PortAudio en Windows).*

### ⚠️ Si usas Antigravity IDE / VS Code y dice que falta `SpeechRecognition`
Si tienes varias versiones de Python instaladas (por ejemplo Python 3.11 y Python 3.14), asegúrate de instalar `requirements.txt` en **el mismo intérprete** que usa tu IDE, o ejecuta con el intérprete correcto:

```powershell
# Ver qué Python está usando tu terminal o IDE:
python -c "import sys; print(sys.executable)"

# Instalar específicamente en ese Python:
python -m pip install -r requirements.txt
```

---

## 🚀 Cómo ejecutar

```powershell
python -X utf8 Proyecto_sistemas_expertos_tableaux_app.py
```

---

## 🧪 Ejemplo rápido de prueba

Entrada:
```text
Si es de día, entonces voy a trabajar
Si llueve, entonces no voy a trabajar
Es de día
```

* **Átomos:** `p = es de día`, `q = voy a trabajar`, `r = llueve`
* **Fórmulas:** `p → q`, `r → ¬q`, `p`
* **Tableau:** `2` ramas cerradas (`✕`) y `1` abierta (`◉`), modelo `p=V, q=V, r=F`
* **Encadenamiento hacia Adelante:** `R3 (p=V)` → `R1 (q=V)` → `R2 (r=F)`
* **Encadenamiento hacia Atrás (`¿voy a trabajar?`):** Demostrada vía `R1` y `R3`
