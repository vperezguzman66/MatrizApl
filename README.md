# 📊 Matriz de Aplicaciones Banco Santander

Aplicación interactiva **Streamlit** para analizar, explorar y visualizar aplicaciones, sus tecnologías y categorías desde un único archivo Excel: **AplicacionesBanco.xlsx**.

## 📋 Características

- **4 tabs interactivos**:
  1. **Resumen**: Lista de todas las aplicaciones con ID, nombre, código Orbis y categorías
  2. **Aplicaciones por Tecnología**: Filtra qué apps usan cada tecnología
  3. **Análisis por Categoría**: Agrupa apps por categoría de infraestructura
  4. **Mapa de Nodos**: Visualización interactiva con grafo de relaciones

- **Grafo interactivo** (PyVis):
  - Nodos: Aplicaciones (azul), Tecnologías (naranja), Categorías (verde)
  - Relaciones: "usa" (app → tecnología), "categoría" (app → categoría)
  - 3 vistas rápidas (presets): App, Tecnología, Categoría
  - Filtros: tipos de relación, máximo conexiones por nodo, nivel de detalle
  - Modo ligero para renderizado más rápido

- **Exportación**: Descarga resultados en Excel (Aplicaciones + hoja de Tecnologías)

---

## ⚡ Instalación

1. **Requisitos previos**: Python 3.12+, pip

2. **Instalar dependencias**:
   ```bash
   pip install -r requirements.txt
   ```

---

## 🚀 Ejecución

### Opción 1: Desde VS Code (Recomendado)
- Presiona **Ctrl+Shift+B** o ve a "Ejecutar → Ejecutar tarea"
- Selecciona **"Ejecutar App Streamlit (8502)"**
- La app se abrirá en http://localhost:8502

### Opción 2: Desde terminal
```bash
streamlit run app.py
```

> Puerto fijo: **8502** (configurado en `.streamlit/config.toml`)

---

## 📁 Estructura

```
c:\ProyectosNTT\MatrizApl\
├── Documentos/
│   └── AplicacionesBanco.xlsx          # Fuente única de datos
├── app.py                               # Aplicación principal
├── requirements.txt                     # Dependencias
├── .streamlit/config.toml               # Configuración
└── README.md                            # Este archivo
```

---

## 📊 Datos de entrada

**AplicacionesBanco.xlsx**:
- **Hoja "Matriz"**: Aplicaciones y tecnologías (fila 2=categorías, fila 3=nombres techs, fila 4+=datos)
- **Hoja "Detalle"**: Detalles por app (#, Nombre, Orbis, Descripción)

---

## ✅ Última actualización

**Mayo 2026** — Versión 2.0 (Simplificada, solo AplicacionesBanco.xlsx)
