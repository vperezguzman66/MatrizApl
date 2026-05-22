from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path
from typing import Dict, List

import networkx as nx
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook


# =====================================================
# Normalización y utilidades
# =====================================================
def normalize_text(value: str) -> str:
    """Normaliza texto: NFKD, minúsculas, solo alphanumerics."""
    value = str(value or "")
    value = unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode("ascii")
    value = value.lower()
    value = re.sub(r"[^a-z0-9\s]", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def is_marked(value) -> bool:
    """Detecta si una celda está marcada (X, 1, SI, etc.)."""
    if value is None:
        return False
    if isinstance(value, (int, float)):
        return value > 0
    text = normalize_text(str(value))
    return text in {"1", "x", "si", "s", "true"}


# =====================================================
# Carga de datos
# =====================================================
@st.cache_data(show_spinner=False)
def load_aplicaciones(path: Path) -> pd.DataFrame:
    """Carga aplicaciones desde AplicacionesBanco.xlsx."""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws_matriz = wb["Matriz"]
    ws_detalle = wb["Detalle"]

    # Extraer encabezados de tecnologías (fila 2 = categorías, fila 3 = nombres)
    cat_row = list(next(ws_matriz.iter_rows(min_row=2, max_row=2, values_only=True)))
    col_row = list(next(ws_matriz.iter_rows(min_row=3, max_row=3, values_only=True)))

    tech_columns = []
    for idx, col_name in enumerate(col_row):
        if idx < 2:
            continue
        if col_name is None:
            continue
        tech_name = str(col_name).strip()
        category = str(cat_row[idx] or "Sin categoría").strip() if idx < len(cat_row) else "Sin categoría"
        tech_columns.append((idx, tech_name, category))

    # Detalle de aplicaciones por índice
    detail_by_id: Dict[int, Dict[str, str]] = {}
    for row in ws_detalle.iter_rows(min_row=3, values_only=True):
        if row[0] is None:
            continue
        try:
            key = int(row[0])
        except Exception:
            continue
        detail_by_id[key] = {
            "Nombre": str(row[1] or "").replace("\n", " ").strip(),
            "Orbis": str(row[2] or "").strip(),
            "Descripcion": str(row[3] or "").replace("\n", " ").strip(),
        }

    # Construir registros
    records = []
    for row in ws_matriz.iter_rows(min_row=4, values_only=True):
        app_cell = row[1] if len(row) > 1 else None
        if app_cell is None:
            continue
        app_text = str(app_cell).strip()

        # Extraer AppID del texto (ej: "05 - Visación y Curse" → 5)
        prefix = re.match(r"^(\d+)", app_text)
        app_id = int(prefix.group(1)) if prefix else None

        # Extraer tecnologías y categorías
        techs = []
        categories = set()
        for col_idx, tech_name, category in tech_columns:
            value = row[col_idx] if col_idx < len(row) else None
            if is_marked(value):
                techs.append(tech_name)
                categories.add(category)

        # Obtener datos del Detalle
        detail = detail_by_id.get(app_id or -1, {})

        record = {
            "AppID": app_id,
            "AplicacionMatriz": app_text,
            "AplicacionNombre": detail.get("Nombre", ""),
            "Orbis": detail.get("Orbis", ""),
            "Descripcion": detail.get("Descripcion", ""),
            "Tecnologias": techs,
            "Categorias": sorted(categories),
        }
        records.append(record)

    return pd.DataFrame(records)


# =====================================================
# Construcción de grafo
# =====================================================
def node_id(node_type: str, label: str) -> str:
    """Genera ID único para un nodo."""
    return f"{node_type}::{label}"


def build_graph_data(apps_df: pd.DataFrame) -> tuple[Dict, List]:
    """Construye grafo: APP → TECH → CAT."""
    nodes: Dict[str, Dict[str, str]] = {}
    edges: List[Dict] = []

    tech_to_apps: Dict[str, List[str]] = {}
    cat_to_apps: Dict[str, List[str]] = {}
    app_description_by_name: Dict[str, str] = {}

    def app_display_name(raw_name: str, fallback_name: str = "") -> str:
        """Devuelve nombre de aplicación legible (sin prefijo numérico), priorizando nombre oficial."""
        preferred = str(raw_name or "").strip()
        if preferred:
            return preferred

        fallback = str(fallback_name or "").strip()
        fallback = re.sub(r"^\d+\s*-\s*", "", fallback).strip()
        return fallback or "Aplicación sin nombre"

    for _, row in apps_df.iterrows():
        app_name = str(row.get("AplicacionMatriz", "") or "").strip()
        if not app_name:
            continue

        app_readable_name = app_display_name(
            str(row.get("AplicacionNombre", "") or ""),
            app_name,
        )

        app_desc = str(row.get("Descripcion", "") or "").strip()
        if app_desc:
            app_description_by_name[app_name] = app_desc

        for tech in row["Tecnologias"] if isinstance(row.get("Tecnologias"), list) else []:
            tech_to_apps.setdefault(str(tech), []).append(app_readable_name)

        for cat in row["Categorias"] if isinstance(row.get("Categorias"), list) else []:
            cat_to_apps.setdefault(str(cat), []).append(app_readable_name)

    def build_node_description(n_type: str, label: str) -> str:
        if n_type == "APP":
            return app_description_by_name.get(label, "Sin descripción disponible")

        if n_type == "TECH":
            apps = sorted(set(tech_to_apps.get(label, [])))
            if not apps:
                return "Tecnología sin aplicaciones relacionadas en el filtro actual"
            return ", ".join(apps)

        if n_type == "CAT":
            apps = sorted(set(cat_to_apps.get(label, [])))
            if not apps:
                return "Categoría sin aplicaciones relacionadas en el filtro actual"
            return ", ".join(apps)

        return "Sin descripción disponible"

    def add_node(n_type: str, label: str):
        nid = node_id(n_type, label)
        if nid not in nodes:
            nodes[nid] = {
                "id": nid,
                "label": label,
                "type": n_type,
                "description": build_node_description(n_type, label),
            }
        return nid

    def add_edge(src: str, dst: str, label: str, weight: float = 1.0):
        edges.append({"source": src, "target": dst, "label": label, "weight": weight})

    # Nodos y aristas: APP → TECH, APP → CAT
    for _, row in apps_df.iterrows():
        app_name = row["AplicacionMatriz"]
        app_id = add_node("APP", app_name)

        for tech in row["Tecnologias"] if isinstance(row["Tecnologias"], list) else []:
            tech_id = add_node("TECH", tech)
            add_edge(app_id, tech_id, "usa", 1.0)

        for cat in row["Categorias"] if isinstance(row["Categorias"], list) else []:
            cat_id = add_node("CAT", cat)
            add_edge(app_id, cat_id, "categoría", 1.0)

    return nodes, edges


def build_subgraph(
    nodes: Dict[str, Dict[str, str]],
    edges: List[Dict],
    base_node_id: str,
    depth: int,
    max_connections_per_node: int = 10,
    allowed_edge_labels: List[str] | None = None,
):
    """Construye subgrafo BFS desde un nodo."""
    filtered_edges = [
        e for e in edges
        if allowed_edge_labels is None or str(e.get("label", "")) in set(allowed_edge_labels)
    ]

    # Construir adyacencia
    adjacency: Dict[str, List[tuple[str, float]]] = {}
    for e in filtered_edges:
        s = str(e["source"])
        t = str(e["target"])
        w = float(e.get("weight", 1.0))
        adjacency.setdefault(s, []).append((t, w))
        adjacency.setdefault(t, []).append((s, w))

    # Ordenar por peso
    for node in adjacency:
        adjacency[node].sort(key=lambda x: x[1], reverse=True)

    # BFS con límite de profundidad
    visited = {base_node_id}
    frontier = {base_node_id}
    for _ in range(depth):
        nxt = set()
        for n in frontier:
            neighbors = adjacency.get(n, [])[:max_connections_per_node]
            for adj, _ in neighbors:
                if adj not in visited:
                    nxt.add(adj)
        visited.update(nxt)
        frontier = nxt

    sub_nodes = {nid: nodes[nid] for nid in visited if nid in nodes}
    sub_edges = [e for e in filtered_edges if e["source"] in sub_nodes and e["target"] in sub_nodes]

    return sub_nodes, sub_edges


def render_network(
    sub_nodes: Dict[str, Dict[str, str]],
    sub_edges: List[Dict],
    selected_node_id: str,
    chart_key: str,
    lightweight_mode: bool = False,
):
    """Renderiza grafo interactivo con Plotly."""
    color_map = {
        "APP": "#1f77b4",   # Azul
        "TECH": "#ff7f0e",  # Naranja
        "CAT": "#2ca02c",   # Verde
    }
    edge_style_map = {
        "usa": {"color": "rgba(87, 160, 255, 0.7)", "label": "Usa tecnología"},
        "categoría": {"color": "rgba(58, 201, 126, 0.7)", "label": "Pertenece a categoría"},
    }

    graph = nx.Graph()
    for node in sub_nodes.values():
        graph.add_node(
            node["id"],
            label=node["label"],
            type=node["type"],
            description=str(node.get("description", "Sin descripción disponible")),
        )

    for edge in sub_edges:
        graph.add_edge(
            str(edge["source"]),
            str(edge["target"]),
            label=str(edge.get("label", "")),
            weight=float(edge.get("weight", 1.0)),
        )

    if graph.number_of_nodes() == 0:
        st.info("No hay nodos para visualizar.")
        return

    layout_k = 1.8 / max(1.0, graph.number_of_nodes() ** 0.5)
    positions = nx.spring_layout(
        graph,
        seed=42,
        k=layout_k,
        iterations=80 if lightweight_mode else 180,
        weight="weight",
    )

    edge_groups: Dict[str, Dict[str, List[float | None] | List[str]]] = {}
    edge_text_x: List[float] = []
    edge_text_y: List[float] = []
    edge_text: List[str] = []
    for source, target, attrs in graph.edges(data=True):
        relation = str(attrs.get("label", ""))
        group = edge_groups.setdefault(relation, {"x": [], "y": []})
        x0, y0 = positions[source]
        x1, y1 = positions[target]
        group["x"].extend([x0, x1, None])
        group["y"].extend([y0, y1, None])
        edge_text_x.append((x0 + x1) / 2)
        edge_text_y.append((y0 + y1) / 2)
        edge_text.append(f"{attrs.get('label', '')} • peso {attrs.get('weight', 1.0):.1f}")

    fig = go.Figure()
    for relation, coords in edge_groups.items():
        style = edge_style_map.get(relation, {"color": "rgba(180, 190, 210, 0.45)", "label": relation or "Relación"})
        fig.add_trace(
            go.Scatter(
                x=coords["x"],
                y=coords["y"],
                mode="lines",
                line=dict(width=2.0, color=style["color"]),
                hoverinfo="skip",
                name=str(style["label"]),
                legendgroup=f"edge-{relation}",
            )
        )

    edge_label_trace = go.Scatter(
        x=edge_text_x,
        y=edge_text_y,
        mode="markers",
        marker=dict(size=8, color="rgba(0,0,0,0)"),
        text=edge_text,
        hovertemplate="%{text}<extra></extra>",
        showlegend=False,
    )
    fig.add_trace(edge_label_trace)

    node_point_to_id: Dict[str, str] = {}

    for node_type in ["APP", "TECH", "CAT"]:
        nodes_of_type = [
            node_id for node_id, attrs in graph.nodes(data=True)
            if attrs.get("type") == node_type and node_id != selected_node_id
        ]
        if not nodes_of_type:
            continue

        fig.add_trace(
            go.Scatter(
                x=[positions[node_id][0] for node_id in nodes_of_type],
                y=[positions[node_id][1] for node_id in nodes_of_type],
                mode="markers",
                text=[graph.nodes[node_id]["label"] for node_id in nodes_of_type],
                customdata=[
                    [
                        node_id,
                        str(graph.nodes[node_id].get("description", "Sin descripción disponible")),
                    ]
                    for node_id in nodes_of_type
                ],
                marker=dict(
                    size=20 if node_type == "APP" else 16,
                    color=color_map.get(node_type, "#7f7f7f"),
                    line=dict(width=1, color="#d9e2f2"),
                    opacity=0.92,
                ),
                hovertemplate=(
                    "<b>%{text}</b><br>"
                    + f"Tipo: {node_type}<br>"
                    + "%{customdata[1]}<extra></extra>"
                ),
                name=f"Nodo {node_type}",
                legendgroup=f"node-{node_type}",
            )
        )
        for node_id in nodes_of_type:
            node_point_to_id[node_id] = node_id

    if selected_node_id in graph.nodes:
        selected_attrs = graph.nodes[selected_node_id]
        fig.add_trace(
            go.Scatter(
                x=[positions[selected_node_id][0]],
                y=[positions[selected_node_id][1]],
                mode="markers+text",
                text=[selected_attrs["label"]],
                customdata=[[
                    selected_node_id,
                    str(selected_attrs.get("description", "Sin descripción disponible")),
                ]],
                textposition="top center",
                textfont=dict(size=13, color="#ffffff"),
                marker=dict(
                    size=28,
                    color=color_map.get(selected_attrs.get("type", "APP"), "#7f7f7f"),
                    line=dict(width=3, color="#ffffff"),
                ),
                hovertemplate=(
                    f"Tipo: {selected_attrs.get('type', 'APP')}<br>"
                    + "%{text}<br>%{customdata[1]}<extra>Nodo seleccionado</extra>"
                ),
                name="Seleccionado",
            )
        )
        node_point_to_id[selected_node_id] = selected_node_id

    fig.update_layout(
        height=720,
        margin=dict(l=20, r=20, t=20, b=20),
        paper_bgcolor="#0e1117",
        plot_bgcolor="#0e1117",
        font=dict(color="#f5f5f5"),
        hovermode="closest",
        showlegend=True,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="left",
            x=0,
            bgcolor="rgba(14,17,23,0.65)",
            bordercolor="rgba(255,255,255,0.08)",
            borderwidth=1,
            font=dict(size=11),
        ),
        dragmode="pan",
        xaxis=dict(visible=False, showgrid=False, zeroline=False),
        yaxis=dict(visible=False, showgrid=False, zeroline=False, scaleanchor="x", scaleratio=1),
    )

    selected_event = st.plotly_chart(
        fig,
        key=chart_key,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        config={
            "displayModeBar": True,
            "scrollZoom": True,
            "doubleClick": "reset",
            "responsive": True,
        },
    )

    clicked_node_id = None
    if isinstance(selected_event, dict):
        points = selected_event.get("selection", {}).get("points", [])
        if points:
            customdata = points[0].get("customdata")
            if isinstance(customdata, list) and customdata:
                candidate = str(customdata[0])
                if candidate in node_point_to_id:
                    clicked_node_id = candidate

    return clicked_node_id


# =====================================================
# Interfaz Streamlit
# =====================================================
def main():
    st.set_page_config(page_title="Matriz de Aplicaciones", layout="wide")
    st.title("📊 Matriz de Aplicaciones Banco Santander")
    st.caption("Análisis interactivo de aplicaciones, tecnologías y categorías • Fuente: AplicacionesBanco.xlsx")

    default_app_file = Path("Documentos") / "AplicacionesBanco.xlsx"

    # Selector de ruta (opcional)
    aplicaciones_path = st.text_input(
        "Ruta AplicacionesBanco.xlsx",
        value=str(default_app_file),
        help="Puede cambiar la ruta si el archivo está en otro lugar",
    )

    if not Path(aplicaciones_path).exists():
        st.error(f"❌ Archivo no encontrado: {aplicaciones_path}")
        st.stop()

    # Cargar datos
    apps_df = load_aplicaciones(Path(aplicaciones_path))

    # Tabs principales
    tab1, tab2, tab3, tab4 = st.tabs([
        "📋 Resumen",
        "🔍 Aplicaciones por Tecnología",
        "📑 Análisis por Categoría",
        "🗺️ Mapa de Nodos",
    ])

    # ===== TAB 1: RESUMEN =====
    with tab1:
        st.subheader("Aplicaciones detectadas")

        display_cols = ["AppID", "AplicacionMatriz", "AplicacionNombre", "Orbis", "Categorias"]
        st.dataframe(
            apps_df[display_cols],
            width="stretch",
            hide_index=True,
            use_container_width=True,
        )

        col1, col2, col3 = st.columns(3)
        col1.metric("📦 Total de aplicaciones", len(apps_df))
        
        total_techs = len(set(
            tech for techs in apps_df["Tecnologias"] if isinstance(techs, list)
            for tech in techs
        ))
        col2.metric("🔧 Tecnologías únicas", total_techs)
        
        total_cats = len(set(
            cat for cats in apps_df["Categorias"] if isinstance(cats, list)
            for cat in cats
        ))
        col3.metric("📂 Categorías", total_cats)

    # ===== TAB 2: APLICACIONES POR TECNOLOGÍA =====
    with tab2:
        st.subheader("Aplicaciones por Tecnología")

        # Construir mapa de tecnologías
        tech_to_apps: Dict[str, List[tuple]] = {}
        for _, app in apps_df.iterrows():
            for tech in app["Tecnologias"] if isinstance(app["Tecnologias"], list) else []:
                if tech not in tech_to_apps:
                    tech_to_apps[tech] = []
                tech_to_apps[tech].append((app["AplicacionMatriz"], app["Orbis"]))

        # Selectbox de tecnología
        tech_options = sorted(tech_to_apps.keys())
        selected_tech = st.selectbox("Selecciona una tecnología", tech_options, index=0)

        if selected_tech:
            st.write(f"**Aplicaciones que usan {selected_tech}:**")
            tech_apps = tech_to_apps[selected_tech]
            
            tech_df = pd.DataFrame(tech_apps, columns=["Aplicación", "Orbis"])
            st.dataframe(tech_df, hide_index=True, width="stretch", use_container_width=True)
            
            col1, col2 = st.columns(2)
            col1.metric("Aplicaciones", len(tech_apps))

    # ===== TAB 3: ANÁLISIS POR CATEGORÍA =====
    with tab3:
        st.subheader("Aplicaciones por Categoría")

        # Construir mapa de categorías
        cat_to_apps: Dict[str, List[tuple]] = {}
        for _, app in apps_df.iterrows():
            for cat in app["Categorias"] if isinstance(app["Categorias"], list) else []:
                if cat not in cat_to_apps:
                    cat_to_apps[cat] = []
                cat_to_apps[cat].append((
                    app["AplicacionMatriz"],
                    app["Orbis"],
                    ", ".join(app["Tecnologias"]) if isinstance(app["Tecnologias"], list) else ""
                ))

        cat_options = sorted(cat_to_apps.keys())
        selected_cat = st.selectbox("Selecciona una categoría", cat_options, index=0)

        if selected_cat:
            st.write(f"**Aplicaciones en {selected_cat}:**")
            cat_apps = cat_to_apps[selected_cat]

            cat_df = pd.DataFrame(
                cat_apps,
                columns=["Aplicación", "Orbis", "Stack Tecnológico"]
            )
            st.dataframe(cat_df, hide_index=True, width="stretch", use_container_width=True)

            col1, col2 = st.columns(2)
            col1.metric("Aplicaciones", len(cat_apps))
            col2.metric("Tecnologías únicas", len(set(
                tech
                for _, _, techs in cat_apps
                for tech in (techs.split(", ") if techs else [])
            )))

    # ===== TAB 4: MAPA DE NODOS =====
    with tab4:
        st.subheader("Vista de Red Interactiva")
        st.caption("Visualiza relaciones entre Aplicaciones, Tecnologías y Categorías")

        # Construir grafo
        nodes, edges = build_graph_data(apps_df)
        node_items = sorted(nodes.values(), key=lambda x: (x["type"], x["label"]))

        # Mapear tipos a etiquetas
        type_labels = {
            "APP": "Aplicación",
            "TECH": "Tecnología",
            "CAT": "Categoría",
        }

        # Construir opciones agrupadas
        grouped_options = []
        for n in node_items:
            grouped_options.append((f"[{type_labels.get(n['type'], n['type'])}] {n['label']}", n["id"]))

        option_labels = [label for label, _ in grouped_options]
        labels_by_type: Dict[str, List[str]] = {}
        for label, nid in grouped_options:
            n_type = str(nid).split("::", 1)[0]
            labels_by_type.setdefault(n_type, []).append(label)

        # Presets
        presets = {
            "app_view": {
                "title": "Vista de Aplicación",
                "relations": ["usa", "categoría"],
                "node_type": "APP",
                "max_connections": 12,
            },
            "tech_view": {
                "title": "Vista de Tecnología",
                "relations": ["usa"],
                "node_type": "TECH",
                "max_connections": 15,
            },
            "cat_view": {
                "title": "Vista de Categoría",
                "relations": ["categoría"],
                "node_type": "CAT",
                "max_connections": 10,
            },
        }

        # Estado de sesión
        if "graph_preset" not in st.session_state:
            st.session_state["graph_preset"] = "app_view"
        if "graph_relations" not in st.session_state:
            st.session_state["graph_relations"] = presets["app_view"]["relations"]
        if "graph_max_conn" not in st.session_state:
            st.session_state["graph_max_conn"] = presets["app_view"]["max_connections"]
        if "graph_selected_label" not in st.session_state:
            st.session_state["graph_selected_label"] = option_labels[0] if option_labels else ""
        if "graph_view_revision" not in st.session_state:
            st.session_state["graph_view_revision"] = 0
        if "graph_pending_selected_label" not in st.session_state:
            st.session_state["graph_pending_selected_label"] = ""

        def apply_preset(preset_key: str):
            preset = presets[preset_key]
            st.session_state["graph_preset"] = preset_key
            st.session_state["graph_relations"] = preset["relations"]
            st.session_state["graph_max_conn"] = preset["max_connections"]
            preferred_labels = labels_by_type.get(preset["node_type"], [])
            if preferred_labels:
                st.session_state["graph_selected_label"] = preferred_labels[0]

        # Botones de preset
        st.caption("⚡ Vistas rápidas")
        p1, p2, p3 = st.columns(3)
        if p1.button("📦 Aplicación", use_container_width=True):
            apply_preset("app_view")
        if p2.button("🔧 Tecnología", use_container_width=True):
            apply_preset("tech_view")
        if p3.button("📂 Categoría", use_container_width=True):
            apply_preset("cat_view")

        st.divider()

        # Selector de nodo
        label_to_id = {label: nid for label, nid in grouped_options}
        pending_label = st.session_state.get("graph_pending_selected_label")
        if pending_label:
            if pending_label in option_labels:
                st.session_state["graph_selected_label"] = pending_label
            st.session_state["graph_pending_selected_label"] = ""

        if st.session_state.get("graph_selected_label") not in option_labels and option_labels:
            st.session_state["graph_selected_label"] = option_labels[0]

        selected_label = st.selectbox(
            "🎯 Nodo base para explorar",
            option_labels,
            key="graph_selected_label",
        )

        col1, col2, col3 = st.columns(3)
        with col1:
            view_mode = st.radio(
                "Nivel de detalle",
                options=["Cercano", "Ampliado"],
                horizontal=False,
            )

        with col2:
            relation_options = ["usa", "categoría"]
            selected_relations = st.multiselect(
                "Tipos de conexión",
                options=relation_options,
                default=st.session_state.get("graph_relations", relation_options),
                key="graph_relations",
            )

        with col3:
            max_connections = st.slider(
                "Máx. conexiones/nodo",
                min_value=3,
                max_value=20,
                value=st.session_state.get("graph_max_conn", 10),
                key="graph_max_conn",
                help="Limita conexiones por nodo para menos ruido visual",
            )

        lightweight_mode = st.toggle(
            "⚡ Modo ligero (render más rápido)",
            value=True,
            help="Menos física de red para respuesta más rápida",
        )

        depth = 1 if view_mode == "Cercano" else 2

        selected_node_id = label_to_id[selected_label]
        sub_nodes, sub_edges = build_subgraph(
            nodes,
            edges,
            selected_node_id,
            depth,
            max_connections_per_node=max_connections,
            allowed_edge_labels=selected_relations,
        )

        # Métricas
        c1, c2, c3 = st.columns(3)
        c1.metric("Nodos", len(sub_nodes))
        c2.metric("Conexiones", len(sub_edges))
        c3.metric("Profundidad", depth)

        base_node_description = str(
            sub_nodes.get(selected_node_id, {}).get("description", "Sin descripción disponible")
        )
        st.caption("🧾 Descripción del nodo base")
        st.info(base_node_description)

        toolbar_col1, toolbar_col2 = st.columns([1, 4])
        with toolbar_col1:
            if st.button("🎯 Recentrar vista", use_container_width=True):
                st.session_state["graph_view_revision"] += 1
                st.rerun()
        with toolbar_col2:
            st.caption("Las etiquetas completas aparecen al pasar el cursor; el nodo seleccionado permanece visible.")

        if len(sub_nodes) <= 1:
            st.info("⚠️ No hay suficientes relaciones para visualizar con los filtros actuales.")
        else:
            clicked_node_id = render_network(
                sub_nodes,
                sub_edges,
                selected_node_id,
                chart_key=(
                    f"graph-plot-{selected_node_id}-{depth}-{max_connections}-"
                    f"{int(lightweight_mode)}-{st.session_state['graph_view_revision']}"
                ),
                lightweight_mode=lightweight_mode,
            )

            if clicked_node_id and clicked_node_id != selected_node_id:
                clicked_type = clicked_node_id.split("::", 1)[0]
                clicked_label = sub_nodes.get(clicked_node_id, {}).get("label", "")
                if clicked_label:
                    new_selected_label = f"[{type_labels.get(clicked_type, clicked_type)}] {clicked_label}"
                    if new_selected_label in option_labels:
                        st.session_state["graph_pending_selected_label"] = new_selected_label
                        st.rerun()

            # Conexiones directas
            direct_edges = [
                e for e in sub_edges
                if e["source"] == selected_node_id or e["target"] == selected_node_id
            ]
            if direct_edges:
                rows = []
                for e in sorted(direct_edges, key=lambda x: float(x["weight"]), reverse=True):
                    source_id = str(e["source"])
                    target_id = str(e["target"])
                    source_node = sub_nodes[source_id]
                    target_node = sub_nodes[target_id]
                    source = source_node["label"]
                    target = target_node["label"]
                    other_id = target_id if source_id == selected_node_id else source_id
                    other_node = sub_nodes.get(other_id, {})
                    other = target if source_id == selected_node_id else source
                    rows.append(
                        {
                            "Conectado a": other,
                            "Descripción nodo dependiente": str(
                                other_node.get("description", "Sin descripción disponible")
                            ),
                            "Tipo": e["label"],
                            "Peso": round(float(e["weight"]), 2),
                        }
                    )

                st.divider()
                st.caption("🔗 Conexiones directas del nodo seleccionado")
                st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")

            # Leyenda
            st.divider()
            legend_df = pd.DataFrame(
                [{"Tipo": v, "Código": k} for k, v in type_labels.items()]
            )
            st.caption("📌 Leyenda de tipos de nodos")
            st.dataframe(legend_df, hide_index=True, width="stretch")

    # ===== EXPORTACIÓN =====
    st.divider()
    st.subheader("💾 Exportar resultados")

    output_file = Path("resultado_aplicaciones.xlsx")
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        apps_df[["AppID", "AplicacionMatriz", "AplicacionNombre", "Orbis", "Descripcion", "Categorias"]].to_excel(
            writer, sheet_name="Aplicaciones", index=False
        )
        
        # Hoja de tecnologías por app
        tech_rows = []
        for _, row in apps_df.iterrows():
            for tech in row["Tecnologias"] if isinstance(row["Tecnologias"], list) else []:
                tech_rows.append({
                    "Aplicación": row["AplicacionMatriz"],
                    "Orbis": row["Orbis"],
                    "Tecnología": tech,
                })
        if tech_rows:
            pd.DataFrame(tech_rows).to_excel(writer, sheet_name="Tecnologias", index=False)

    with open(output_file, "rb") as f:
        st.download_button(
            "📥 Descargar resultado_aplicaciones.xlsx",
            data=f,
            file_name="resultado_aplicaciones.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx

        if get_script_run_ctx() is None:
            print(
                "Esta aplicación es Streamlit y debe ejecutarse con:"
                "\n\n  streamlit run app.py\n"
            )
            sys.exit(0)
    except Exception:
        pass

    main()
