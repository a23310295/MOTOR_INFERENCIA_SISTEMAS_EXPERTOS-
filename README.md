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
