#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
  SISTEMA EXPERTO DE LÓGICA PROPOSICIONAL — TABLEAUX, INFERENCIA Y VOZ
  Implementado con Procesamiento de Lenguaje Natural en Español
================================================================================
  Autor   : ROBERTO GAEL LOPEZ ANDRADE 
  Versión : 4.0 (Tableaux Semánticos + Encadenamiento hacia Adelante +
            Encadenamiento hacia Atrás por Metas + Interfaz de Voz STT/TTS +
            Persistencia automática y selector de casos)
================================================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox, font, simpledialog
import re
import os
import json
import math
import queue
import threading
import unicodedata
import array
from dataclasses import dataclass, field
from typing import Optional, List, Tuple, Dict, Set
from copy import deepcopy

# Importaciones opcionales para Interfaz de Voz (STT y TTS)
try:
    import speech_recognition as sr
except ImportError:
    sr = None

try:
    import pyaudio  # noqa: F401
    _HAS_PYAUDIO = True
except ImportError:
    _HAS_PYAUDIO = False

try:
    import sounddevice as sd
except ImportError:
    sd = None

try:
    import pyttsx3
except ImportError:
    pyttsx3 = None

try:
    import pythoncom
except ImportError:
    pythoncom = None

try:
    import win32com.client as win32_client
except ImportError:
    win32_client = None


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 1: REPRESENTACIÓN DE FÓRMULAS LÓGICAS
# ─────────────────────────────────────────────────────────────────────────────

class Formula:
    """
    Representa una Fórmula Bien Formada (WFF) de la Lógica Proposicional.
    Almacena la fórmula como un árbol de sintaxis abstracta (AST).

    Tipos de nodo:
      - 'atom'  : Literal proposicional (p, q, r, ...)
      - 'neg'   : Negación ¬A
      - 'and'   : Conjunción A ∧ B
      - 'or'    : Disyunción A ∨ B
      - 'impl'  : Condicional / Implicación A → B
      - 'bimp'  : Bicondicional / Doble Implicación A ↔ B
    """

    SYMBOLS = {
        'neg': '¬', 'and': '∧', 'or': '∨',
        'impl': '→', 'bimp': '↔'
    }

    CONNECTOR_NAMES = {
        'atom': 'Átomo (Proposición simple)',
        'neg':  'Negación (¬)',
        'and':  'Conjunción (∧)',
        'or':   'Disyunción (∨)',
        'impl': 'Condicional / Implicación (→)',
        'bimp': 'Bicondicional (↔)'
    }

    def __init__(self, kind: str, name: str = '',
                 left: 'Formula' = None, right: 'Formula' = None):
        self.kind  = kind    # Tipo de nodo
        self.name  = name    # Nombre del átomo (si kind == 'atom')
        self.left  = left    # Sub-fórmula izquierda
        self.right = right   # Sub-fórmula derecha

    # ── Constructores estáticos de conveniencia ──────────────────────────────

    @staticmethod
    def atom(name: str) -> 'Formula':
        return Formula('atom', name=name)

    @staticmethod
    def neg(f: 'Formula') -> 'Formula':
        return Formula('neg', left=f)

    @staticmethod
    def and_(l: 'Formula', r: 'Formula') -> 'Formula':
        return Formula('and', left=l, right=r)

    @staticmethod
    def or_(l: 'Formula', r: 'Formula') -> 'Formula':
        return Formula('or', left=l, right=r)

    @staticmethod
    def impl(l: 'Formula', r: 'Formula') -> 'Formula':
        return Formula('impl', left=l, right=r)

    @staticmethod
    def bimp(l: 'Formula', r: 'Formula') -> 'Formula':
        return Formula('bimp', left=l, right=r)

    def connector_description(self) -> str:
        """Devuelve el nombre legible en español del conector principal."""
        if self.kind == 'neg':
            if self.left and self.left.kind != 'atom':
                return f"Negación de {self.left.connector_description().split(' ')[0]}"
            return 'Negación (¬)'
        return self.CONNECTOR_NAMES.get(self.kind, 'Desconocido')

    # ── Representación en cadena ─────────────────────────────────────────────

    def __str__(self) -> str:
        if self.kind == 'atom':
            return self.name
        if self.kind == 'neg':
            inner = str(self.left)
            if self.left.kind == 'atom':
                return f'¬{inner}'
            return f'¬({inner})'
        sym = self.SYMBOLS[self.kind]
        ls = str(self.left)
        rs = str(self.right)
        if self.left.kind not in ('atom', 'neg'):
            ls = f'({ls})'
        if self.right.kind not in ('atom', 'neg'):
            rs = f'({rs})'
        return f'{ls} {sym} {rs}'

    def __eq__(self, other) -> bool:
        if not isinstance(other, Formula):
            return False
        return str(self) == str(other)

    def __hash__(self):
        return hash(str(self))

    def clone(self) -> 'Formula':
        """Copia profunda de la fórmula."""
        return deepcopy(self)

    def atoms(self) -> set:
        """Retorna el conjunto de nombres de átomos en la fórmula."""
        if self.kind == 'atom':
            return {self.name}
        result = set()
        if self.left:
            result |= self.left.atoms()
        if self.right:
            result |= self.right.atoms()
        return result


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 2: PARSER DE LENGUAJE NATURAL EN ESPAÑOL
# ─────────────────────────────────────────────────────────────────────────────

class NLPParser:
    """
    Convierte oraciones en español a Fórmulas Bien Formadas (WFF).

    Estrategia de análisis:
      1. Detectar el conectivo principal de mayor alcance.
      2. Normalizar texto (minúsculas, sin puntuación irrelevante).
      3. Mapear proposiciones simples a letras proposicionales.
      4. Reutilizar la misma letra cuando la misma idea se repite (con o sin tildes).
    """

    def __init__(self):
        self._prop_map: Dict[str, str] = {}
        self._prop_map_unaccented: Dict[str, str] = {}
        self.atom_descriptions: Dict[str, str] = {}
        self._letter_index = 0

    @staticmethod
    def _strip_accents(text: str) -> str:
        """Elimina diacríticos/tildes para comparación tolerante (útil en voz)."""
        nfkd = unicodedata.normalize('NFKD', text)
        return ''.join(c for c in nfkd if not unicodedata.combining(c))

    def _next_letter(self) -> str:
        """Genera la siguiente letra proposicional disponible."""
        letters = list('pqrstuvwxyz')
        if self._letter_index < len(letters):
            l = letters[self._letter_index]
        else:
            l = f'p{self._letter_index - len(letters) + 2}'
        self._letter_index += 1
        return l

    def _normalize(self, text: str) -> str:
        """Normaliza texto: minúsculas, sin puntuación, sin espacios extra."""
        text = text.lower().strip()
        text = re.sub(r'[",;:.!?¡¿]', '', text)
        text = re.sub(r'\s+', ' ', text)
        return text.strip()

    def _get_or_create_atom(self, text: str, allow_new: bool = True) -> Tuple[Optional[str], bool, str]:
        """
        Obtiene o crea la letra proposicional para una proposición simple.
        Detecta si hay negación y la separa del núcleo proposicional.
        Retorna: (letra | None, es_negada, texto_limpio)
        """
        text = self._normalize(text)

        negated = False
        neg_match = re.match(
            r'^(no|jamás|nunca)\s+(.+)$', text, re.IGNORECASE
        )
        if neg_match:
            negated = True
            text = neg_match.group(2).strip()
        elif re.search(r'\s+(?:no|jamás|nunca)\s+', text, re.IGNORECASE):
            # También detecta negación interna sujeto + "no" + verbo (ej. "Juan no estudia")
            negated = True
            text = re.sub(r'\s+(?:no|jamás|nunca)\s+', ' ', text, count=1, flags=re.IGNORECASE).strip()

        text = re.sub(r'^ni\s+', '', text).strip()

        if text in self._prop_map:
            return self._prop_map[text], negated, text

        unacc = self._strip_accents(text)
        if unacc in self._prop_map_unaccented:
            return self._prop_map_unaccented[unacc], negated, text

        if not allow_new:
            return None, negated, text

        letter = self._next_letter()
        self._prop_map[text] = letter
        self._prop_map_unaccented[unacc] = letter
        self.atom_descriptions[letter] = text
        return letter, negated, text

    def _text_to_formula(
        self, text: str, allow_new: bool = True,
        missing_props: Optional[List[str]] = None
    ) -> Optional[Formula]:
        """Convierte recursivamente un fragmento de texto en una Formula."""
        text = self._normalize(text)
        if not text:
            return None

        # ── Bicondicional: "si y solo si" ────────────────────────────────────
        bimp_match = re.search(r'\bsi y s[oó]lo si\b', text, re.IGNORECASE)
        if bimp_match:
            left_txt  = text[:bimp_match.start()].strip()
            right_txt = text[bimp_match.end():].strip()
            left_f  = self._text_to_formula(left_txt, allow_new, missing_props)
            right_f = self._text_to_formula(right_txt, allow_new, missing_props)
            if left_f and right_f:
                return Formula.bimp(left_f, right_f)
            return None

        # ── Implicación: "si ... entonces ..." ───────────────────────────────
        impl_match = re.match(
            r'^si\s+(.+?)\s+entonces\s+(.+)$', text, re.IGNORECASE
        )
        if impl_match:
            antecedent = impl_match.group(1).strip()
            consequent = impl_match.group(2).strip()
            left_f  = self._text_to_formula(antecedent, allow_new, missing_props)
            right_f = self._text_to_formula(consequent, allow_new, missing_props)
            if left_f and right_f:
                return Formula.impl(left_f, right_f)
            return None

        # ── Implicación alternativa: "implica", "por lo tanto" ───────────────
        for trigger in [r'\bimplica\b', r'\bpor lo tanto\b', r'\bpor tanto\b']:
            m = re.search(trigger, text, re.IGNORECASE)
            if m:
                left_txt  = text[:m.start()].strip()
                right_txt = text[m.end():].strip()
                left_f  = self._text_to_formula(left_txt, allow_new, missing_props)
                right_f = self._text_to_formula(right_txt, allow_new, missing_props)
                if left_f and right_f:
                    return Formula.impl(left_f, right_f)
                return None

        # ── Conjunción: " y " ────────────────────────────────────────────────
        and_parts = self._split_by_connective(
            text, r'\s+y\s+(?!s[oó]lo si)', 'and'
        )
        if and_parts:
            formulas = [self._text_to_formula(p, allow_new, missing_props) for p in and_parts]
            if any(f is None for f in formulas):
                return None
            if len(formulas) >= 2:
                result = formulas[0]
                for f in formulas[1:]:
                    result = Formula.and_(result, f)
                return result

        # ── Disyunción: " o " ────────────────────────────────────────────────
        or_parts = self._split_by_connective(text, r'\s+[ou]\s+', 'or')
        if or_parts:
            formulas = [self._text_to_formula(p, allow_new, missing_props) for p in or_parts]
            if any(f is None for f in formulas):
                return None
            if len(formulas) >= 2:
                result = formulas[0]
                for f in formulas[1:]:
                    result = Formula.or_(result, f)
                return result

        # ── Proposición simple (con posible negación) ─────────────────────────
        letter, negated, clean_prop = self._get_or_create_atom(text, allow_new=allow_new)
        if letter is None:
            if missing_props is not None:
                missing_props.append(clean_prop)
            return None

        f = Formula.atom(letter)
        if negated:
            f = Formula.neg(f)
        return f

    def _split_by_connective(self, text: str, pattern: str,
                              kind: str) -> Optional[List[str]]:
        parts = re.split(pattern, text, flags=re.IGNORECASE)
        if len(parts) >= 2 and all(p.strip() for p in parts):
            return [p.strip() for p in parts]
        return None

    def parse_knowledge_base(self, raw_text: str) -> List[Tuple[str, Formula]]:
        self.__init__()
        sentences = []
        lines = [l.strip() for l in raw_text.split('\n') if l.strip()]
        for line in lines:
            sub = re.split(r'\.\s*', line)
            for s in sub:
                s = s.strip().strip('"\'').strip()
                if s:
                    sentences.append(s)

        results = []
        for sentence in sentences:
            formula = self._text_to_formula(sentence, allow_new=True)
            if formula:
                results.append((sentence, formula))

        return results

    def parse_goal(self, goal_text: str) -> Tuple[Optional[Formula], Optional[str]]:
        """
        Convierte una pregunta o meta en español (ej. '¿voy a trabajar?', 'no llueve', 'q')
        en una Formula usando únicamente los átomos ya registrados en la Base de Conocimiento.
        Retorna: (Formula | None, mensaje_error | None)
        """
        cleaned = goal_text.strip()
        cleaned = re.sub(r'[¿?¡!.]', '', cleaned).strip()

        # Quitar frases introductorias típicas de consulta oral/escrita
        cleaned = re.sub(
            r'^(?:meta\s*:?\s*|pregunta\s*:?\s*|dime\s+si\s+|'
            r'es\s+(?:cierto|verdad)\s+que\s+|'
            r'se\s+(?:puede\s+)?(?:demostrar|cumple|deduce)\s+que\s+|'
            r'puedo\s+(?:concluir|demostrar)\s+que\s+)',
            '', cleaned, flags=re.IGNORECASE
        ).strip()

        if not cleaned:
            return None, 'Escribe o dicta una meta para demostrar (ejemplo: "¿voy a trabajar?").'

        # Soporte directo si el usuario ingresa el símbolo atómico (ej. 'q' o '¬q')
        low = cleaned.lower().strip()
        if low in self.atom_descriptions:
            return Formula.atom(low), None

        neg_sym_match = re.match(r'^(?:¬|!|no\s+)([a-z]\d*)$', low)
        if neg_sym_match and neg_sym_match.group(1) in self.atom_descriptions:
            return Formula.neg(Formula.atom(neg_sym_match.group(1))), None

        missing: List[str] = []
        formula = self._text_to_formula(cleaned, allow_new=False, missing_props=missing)
        if formula is None:
            if missing:
                return None, (
                    f"La proposición '{missing[0]}' no forma parte de la Base de Conocimiento actual. "
                    f"Verifica que coincida con alguno de los átomos registrados."
                )
            return None, f"No se pudo interpretar la meta '{goal_text}'."

        return formula, None


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 3: NODO Y RAMA DEL TABLEAU CON SOPORTE PARA ÁRBOL JERÁRQUICO
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class TableauNode:
    formula:   Formula
    processed: bool = False
    source:    str  = ''

    def __str__(self):
        tick = '✓' if self.processed else ' '
        return f'[{tick}] {self.formula}'


class TableauBranch:
    _id_counter = 0

    def __init__(self, nodes: List[TableauNode] = None, parent: Optional['TableauBranch'] = None):
        TableauBranch._id_counter += 1
        self.id = TableauBranch._id_counter
        self.nodes = list(nodes) if nodes else []
        self.closed = False
        self.parent = parent
        self.parent_id = parent.id if parent else -1
        self.close_reason = ''
        self.children: List['TableauBranch'] = []
        self.step_added_formulas: List[Formula] = []
        self.branch_label: str = ''

    def add(self, formula: Formula, source: str = '') -> 'TableauBranch':
        if not any(str(n.formula) == str(formula) for n in self.nodes):
            self.nodes.append(TableauNode(formula=formula, source=source))
            self.step_added_formulas.append(formula)
        return self

    def literals(self) -> Dict[str, bool]:
        result = {}
        for node in self.nodes:
            f = node.formula
            if f.kind == 'atom':
                result[f.name] = True
            elif f.kind == 'neg' and f.left.kind == 'atom':
                result[f.left.name] = False
        return result

    def check_closed(self) -> bool:
        pos_atoms = {
            node.formula.name
            for node in self.nodes
            if node.formula.kind == 'atom'
        }
        neg_atoms = {
            node.formula.left.name
            for node in self.nodes
            if node.formula.kind == 'neg' and node.formula.left.kind == 'atom'
        }
        intersection = pos_atoms & neg_atoms
        if intersection:
            atom = next(iter(intersection))
            self.closed = True
            self.close_reason = f'{atom} y ¬{atom}'
            return True
        return False

    def next_unprocessed(self) -> Optional[TableauNode]:
        for node in self.nodes:
            if not node.processed and not self._is_literal(node.formula):
                return node
        return None

    @staticmethod
    def _is_literal(f: Formula) -> bool:
        return (f.kind == 'atom' or
                (f.kind == 'neg' and f.left.kind == 'atom'))

    def is_complete(self) -> bool:
        if self.closed:
            return True
        return self.next_unprocessed() is None

    def clone_nodes(self) -> List[TableauNode]:
        return [TableauNode(
            formula=n.formula.clone(),
            processed=n.processed,
            source=n.source
        ) for n in self.nodes]

    def model(self, all_atoms: set) -> Dict[str, bool]:
        lits = self.literals()
        m = {}
        for atom in sorted(all_atoms):
            m[atom] = lits.get(atom, False)
        return m


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 4: MOTOR DE TABLEAUX SEMÁNTICOS
# ─────────────────────────────────────────────────────────────────────────────

class TableauxEngine:
    def __init__(self):
        self.root: Optional[TableauBranch] = None
        self.active_branches: List[TableauBranch] = []
        self.all_created_branches: List[TableauBranch] = []
        self.steps: List[dict] = []
        self.all_atoms: set = set()

    def initialize(self, formulas: List[Formula]):
        TableauBranch._id_counter = 0
        root = TableauBranch()
        root.branch_label = "Raíz (Premisas)"
        for f in formulas:
            root.add(f, source='KB')
            self.all_atoms |= f.atoms()

        root.check_closed()
        self.root = root
        self.active_branches = [root]
        self.all_created_branches = [root]

    def expand(self) -> bool:
        for branch in self.active_branches:
            if branch.closed or branch.is_complete():
                continue

            node = branch.next_unprocessed()
            if node is None:
                continue

            node.processed = True
            f = node.formula

            # Doble Negación: ¬¬A → A (Regla Alfa)
            if f.kind == 'neg' and f.left.kind == 'neg':
                inner = f.left.left.clone()
                branch.add(inner, source='¬¬ elim')
                self.steps.append({
                    'rule': 'Alfa (Lineal)',
                    'rule_name': 'Eliminación de Doble Negación (¬¬A)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(inner)],
                    'splits': False,
                    'explanation': f"Como se tiene ¬¬({inner}), por equivalencia de doble negación se deduce directamente que '{inner}' es verdadero en la misma rama (no ramifica)."
                })
                branch.check_closed()
                return True

            # Conjunción: A ∧ B → A, B (Regla Alfa)
            if f.kind == 'and':
                branch.add(f.left.clone(),  source='∧ elim L')
                branch.add(f.right.clone(), source='∧ elim R')
                self.steps.append({
                    'rule': 'Alfa (Lineal)',
                    'rule_name': 'Descomposición de Conjunción (A ∧ B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(f.left), str(f.right)],
                    'splits': False,
                    'explanation': f"Para que la conjunción '{f}' sea verdadera, deben ser verdaderos ambos términos. Por tanto, se añaden '{f.left}' y '{f.right}' a la misma rama sin ramificar."
                })
                branch.check_closed()
                return True

            # ¬(A ∨ B) → ¬A, ¬B (Regla Alfa)
            if f.kind == 'neg' and f.left.kind == 'or':
                na = Formula.neg(f.left.left.clone())
                nb = Formula.neg(f.left.right.clone())
                branch.add(na, source='¬∨ elim L')
                branch.add(nb, source='¬∨ elim R')
                self.steps.append({
                    'rule': 'Alfa (Lineal)',
                    'rule_name': 'Negación de Disyunción ¬(A ∨ B) [De Morgan]',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(na), str(nb)],
                    'splits': False,
                    'explanation': f"Negar una disyunción ¬({f.left}) exige que ambas opciones sean falsas. Por Ley de De Morgan se agregan simultáneamente '{na}' y '{nb}' a la misma rama."
                })
                branch.check_closed()
                return True

            # ¬(A → B) → A, ¬B (Regla Alfa)
            if f.kind == 'neg' and f.left.kind == 'impl':
                a  = f.left.left.clone()
                nb = Formula.neg(f.left.right.clone())
                branch.add(a,  source='¬→ elim antec')
                branch.add(nb, source='¬→ elim cons')
                self.steps.append({
                    'rule': 'Alfa (Lineal)',
                    'rule_name': 'Negación de Condicional ¬(A → B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(a), str(nb)],
                    'splits': False,
                    'explanation': f"Un condicional sólo es falso cuando el antecedente es verdadero y el consecuente falso. De ¬({f.left}) se infiere que '{a}' es V y '{nb}' es V."
                })
                branch.check_closed()
                return True

            # Disyunción: A ∨ B (Regla Beta)
            if f.kind == 'or':
                left_branch, right_branch = self._split_branch(
                    branch,
                    f.left.clone(),
                    f.right.clone(),
                    '∨ izq', '∨ der',
                    label_left=f"{f.left}",
                    label_right=f"{f.right}"
                )
                self.steps.append({
                    'rule': 'Beta (Ramificada)',
                    'rule_name': 'Bifurcación de Disyunción (A ∨ B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(f.left), str(f.right)],
                    'splits': True,
                    'children': [left_branch.id, right_branch.id],
                    'explanation': f"La disyunción '{f}' se cumple si al menos uno es verdadero. Se abren dos alternativas independientes: el camino izquierdo con '{f.left}' y el derecho con '{f.right}'."
                })
                return True

            # Implicación: A → B (Regla Beta)
            if f.kind == 'impl':
                na = Formula.neg(f.left.clone())
                b  = f.right.clone()
                left_branch, right_branch = self._split_branch(
                    branch, na, b,
                    '→ izq', '→ der',
                    label_left=f"¬{f.left}",
                    label_right=f"{b}"
                )
                self.steps.append({
                    'rule': 'Beta (Ramificada)',
                    'rule_name': 'Bifurcación de Implicación (A → B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(na), str(b)],
                    'splits': True,
                    'children': [left_branch.id, right_branch.id],
                    'explanation': f"Por equivalencia material, '{f}' equivale a ¬({f.left}) ∨ {b}. Por lo tanto, el árbol se ramifica en dos caminos: o bien el antecedente es falso ('{na}') o bien el consecuente es verdadero ('{b}')."
                })
                return True

            # ¬(A ∧ B) (Regla Beta)
            if f.kind == 'neg' and f.left.kind == 'and':
                na = Formula.neg(f.left.left.clone())
                nb = Formula.neg(f.left.right.clone())
                left_branch, right_branch = self._split_branch(
                    branch, na, nb,
                    '¬∧ izq', '¬∧ der',
                    label_left=f"{na}",
                    label_right=f"{nb}"
                )
                self.steps.append({
                    'rule': 'Beta (Ramificada)',
                    'rule_name': 'Negación de Conjunción ¬(A ∧ B) [De Morgan]',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(na), str(nb)],
                    'splits': True,
                    'children': [left_branch.id, right_branch.id],
                    'explanation': f"Para que la conjunción sea falsa, al menos uno de sus miembros debe fallar. Se abren dos ramas: una donde falla el primero ('{na}') y otra donde falla el segundo ('{nb}')."
                })
                return True

            # Bicondicional: A ↔ B (Regla Beta)
            if f.kind == 'bimp':
                ab   = Formula.and_(f.left.clone(), f.right.clone())
                nanb = Formula.and_(
                    Formula.neg(f.left.clone()),
                    Formula.neg(f.right.clone())
                )
                left_branch, right_branch = self._split_branch(
                    branch, ab, nanb,
                    '↔ izq', '↔ der',
                    label_left=f"{f.left} ∧ {f.right}",
                    label_right=f"¬{f.left} ∧ ¬{f.right}"
                )
                self.steps.append({
                    'rule': 'Beta (Ramificada)',
                    'rule_name': 'Bifurcación de Bicondicional (A ↔ B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(ab), str(nanb)],
                    'splits': True,
                    'children': [left_branch.id, right_branch.id],
                    'explanation': f"El bicondicional '{f}' es verdadero si ambos tienen el mismo valor de verdad. Se bifurca en: camino 1 (ambos verdaderos: '{ab}') y camino 2 (ambos falsos: '{nanb}')."
                })
                return True

            # ¬(A ↔ B) (Regla Beta)
            if f.kind == 'neg' and f.left.kind == 'bimp':
                anb  = Formula.and_(
                    f.left.left.clone(),
                    Formula.neg(f.left.right.clone())
                )
                nab  = Formula.and_(
                    Formula.neg(f.left.left.clone()),
                    f.left.right.clone()
                )
                left_branch, right_branch = self._split_branch(
                    branch, anb, nab,
                    '¬↔ izq', '¬↔ der',
                    label_left=f"{f.left.left} ∧ ¬{f.left.right}",
                    label_right=f"¬{f.left.left} ∧ {f.left.right}"
                )
                self.steps.append({
                    'rule': 'Beta (Ramificada)',
                    'rule_name': 'Negación de Bicondicional ¬(A ↔ B)',
                    'from': str(f),
                    'branch': branch.id,
                    'adds': [str(anb), str(nab)],
                    'splits': True,
                    'children': [left_branch.id, right_branch.id],
                    'explanation': f"Un bicondicional es falso cuando sus valores difieren. Se ramifica en: '{anb}' (primero V, segundo F) o '{nab}' (primero F, segundo V)."
                })
                return True

        return False

    def _split_branch(
        self, parent: TableauBranch,
        left_formula: Formula, right_formula: Formula,
        left_src: str, right_src: str,
        label_left: str = '', label_right: str = ''
    ) -> Tuple[TableauBranch, TableauBranch]:
        left_branch = TableauBranch(
            nodes=parent.clone_nodes(),
            parent=parent
        )
        left_branch.branch_label = label_left or str(left_formula)
        left_branch.add(left_formula, source=left_src)
        left_branch.check_closed()

        right_branch = TableauBranch(
            nodes=parent.clone_nodes(),
            parent=parent
        )
        right_branch.branch_label = label_right or str(right_formula)
        right_branch.add(right_formula, source=right_src)
        right_branch.check_closed()

        parent.children = [left_branch, right_branch]
        self.all_created_branches.extend([left_branch, right_branch])

        idx = self.active_branches.index(parent)
        self.active_branches[idx:idx+1] = [left_branch, right_branch]

        return left_branch, right_branch

    def run(self, max_steps: int = 200) -> bool:
        changed = True
        step_count = 0
        while changed and step_count < max_steps:
            changed = self.expand()
            step_count += 1
        return step_count > 0

    @property
    def branches(self) -> List[TableauBranch]:
        return self.active_branches

    def open_branches(self) -> List[TableauBranch]:
        return [b for b in self.active_branches if not b.closed]

    def is_unsatisfiable(self) -> bool:
        return all(b.closed for b in self.active_branches)

    def models(self) -> List[Dict[str, bool]]:
        return [b.model(self.all_atoms) for b in self.open_branches()]


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 4B: UTILIDADES DE EVALUACIÓN LÓGICA Y MOTORES DE INFERENCIA
# ─────────────────────────────────────────────────────────────────────────────

def eval_formula_3val(formula: Formula, facts: Dict[str, bool]) -> Optional[bool]:
    """
    Evalúa una fórmula en lógica trivaluada (True, False, None = desconocido)
    usando los hechos conocidos hasta el momento.
    """
    if formula.kind == 'atom':
        return facts.get(formula.name, None)
    if formula.kind == 'neg':
        val = eval_formula_3val(formula.left, facts)
        return None if val is None else (not val)
    if formula.kind == 'and':
        l = eval_formula_3val(formula.left, facts)
        r = eval_formula_3val(formula.right, facts)
        if l is False or r is False:
            return False
        if l is True and r is True:
            return True
        return None
    if formula.kind == 'or':
        l = eval_formula_3val(formula.left, facts)
        r = eval_formula_3val(formula.right, facts)
        if l is True or r is True:
            return True
        if l is False and r is False:
            return False
        return None
    if formula.kind == 'impl':
        l = eval_formula_3val(formula.left, facts)
        r = eval_formula_3val(formula.right, facts)
        if l is False or r is True:
            return True
        if l is True and r is False:
            return False
        return None
    if formula.kind == 'bimp':
        l = eval_formula_3val(formula.left, facts)
        r = eval_formula_3val(formula.right, facts)
        if l is not None and r is not None:
            return l == r
        return None
    return None


def extract_implied_literals(formula: Formula, target: bool) -> Optional[List[Tuple[str, bool]]]:
    """
    Si forzar `formula == target` determina unívocamente uno o más literales,
    devuelve la lista `[(atom, bool), ...]`. Si requiere ramificar, retorna None.
    """
    if formula.kind == 'atom':
        return [(formula.name, target)]
    if formula.kind == 'neg':
        return extract_implied_literals(formula.left, not target)
    if formula.kind == 'and' and target is True:
        l = extract_implied_literals(formula.left, True)
        r = extract_implied_literals(formula.right, True)
        if l is not None and r is not None:
            return l + r
    if formula.kind == 'or' and target is False:
        l = extract_implied_literals(formula.left, False)
        r = extract_implied_literals(formula.right, False)
        if l is not None and r is not None:
            return l + r
    if formula.kind == 'impl' and target is False:
        l = extract_implied_literals(formula.left, True)
        r = extract_implied_literals(formula.right, False)
        if l is not None and r is not None:
            return l + r
    return None


def format_condition_truth(formula: Formula, facts: Dict[str, bool]) -> str:
    """Formatea de manera legible qué valores de hechos satisfacen una subfórmula."""
    if formula.kind == 'atom':
        val = 'V' if facts.get(formula.name) else 'F'
        return f'{formula.name} es {val}'
    if formula.kind == 'neg' and formula.left.kind == 'atom':
        a = formula.left.name
        val = 'V' if facts.get(a) else 'F'
        return f'{a} es {val} (por tanto ¬{a} es {"F" if facts.get(a) else "V"})'
    parts = []
    for a in sorted(formula.atoms()):
        if a in facts:
            parts.append(f"{a} es {'V' if facts[a] else 'F'}")
    return ' y '.join(parts) if parts else str(formula)


class ForwardChainingEngine:
    """
    Motor de Encadenamiento hacia ADELANTE (Forward Chaining / Guiado por Datos).

    Parte de los hechos conocidos en la Base de Conocimiento y dispara reglas
    iterativamente (Modus Ponens, Silogismo Disyuntivo, Bicondicional y Modus Tollens)
    hasta alcanzar un punto fijo donde no se pueden deducir más hechos nuevos.
    """

    def __init__(self, parsed_rules: List[Tuple[str, Formula]], atom_descriptions: Dict[str, str]):
        self.rules: List[Tuple[str, str, Formula]] = [
            (f'R{i+1}', txt, form) for i, (txt, form) in enumerate(parsed_rules)
        ]
        self.atom_descriptions = dict(atom_descriptions)
        self.facts: Dict[str, bool] = {}
        self.initial_facts: Dict[str, Tuple[bool, str]] = {}
        self.fact_sources: Dict[str, str] = {}
        self.steps: List[dict] = []
        self.contradiction: Optional[str] = None

    def _apply_literals(
        self, rid: str, rformula: Formula, rtext: str,
        mechanism: str, cond_text: str, lits: List[Tuple[str, bool]]
    ) -> bool:
        """
        Registra los literales deducidos. Retorna True si aportó al menos un hecho nuevo
        o detectó una contradicción.
        """
        new_parts = []
        for atom, val in lits:
            val_lbl = 'V' if val else 'F'
            desc = self.atom_descriptions.get(atom, '')
            desc_txt = f' ({desc})' if desc else ''
            if atom in self.facts:
                if self.facts[atom] != val:
                    old_lbl = 'V' if self.facts[atom] else 'F'
                    msg = (
                        f"Contradicción en {rid} ({rformula}): deduce {atom} = {val_lbl}{desc_txt}, "
                        f"pero ya se sabía que {atom} = {old_lbl} (por {self.fact_sources[atom]})."
                    )
                    self.contradiction = msg
                    self.steps.append({
                        'order': len(self.steps) + 1,
                        'rule_id': rid,
                        'rule_formula': str(rformula),
                        'mechanism': f'{mechanism} [CONTRADICCIÓN]',
                        'condition': cond_text,
                        'conclusion': f'{atom} = {val_lbl} vs {old_lbl}',
                        'detail': f"{rid} entra en contradicción: {cond_text} → deduce {atom} = {val_lbl}, pero {atom} ya era {old_lbl}.",
                        'is_contradiction': True,
                        'is_initial': mechanism == 'Hecho Inicial'
                    })
                    return True
            else:
                self.facts[atom] = val
                self.fact_sources[atom] = rid
                if mechanism == 'Hecho Inicial':
                    self.initial_facts[atom] = (val, rid)
                new_parts.append(f'{atom} = {val_lbl}{desc_txt}')

        if not new_parts:
            return False

        concl_str = ', '.join(new_parts)
        if mechanism == 'Hecho Inicial':
            detail = f"{rid} establece el hecho inicial: {concl_str}"
        else:
            detail = f"{rid} se dispara porque {cond_text} → {concl_str}"

        self.steps.append({
            'order': len(self.steps) + 1,
            'rule_id': rid,
            'rule_formula': str(rformula),
            'mechanism': mechanism,
            'condition': cond_text,
            'conclusion': concl_str,
            'detail': detail,
            'is_contradiction': False,
            'is_initial': mechanism == 'Hecho Inicial'
        })
        return True

    def run(self, max_iterations: int = 100):
        # 1. Extraer todos los hechos iniciales (literales o conjunciones de literales)
        for rid, rtext, f in self.rules:
            init_lits = extract_implied_literals(f, True)
            if init_lits:
                self._apply_literals(rid, f, rtext, 'Hecho Inicial', 'Premisa directa', init_lits)
                if self.contradiction:
                    return

        # 2. Ciclo de disparo de reglas hacia adelante
        fired_keys: Set[Tuple[str, str]] = set()
        iterations = 0
        changed = True

        while changed and iterations < max_iterations and not self.contradiction:
            changed = False
            iterations += 1

            # Pasada A: Reglas directas (Modus Ponens, Bicondicional directo, Silogismo Disyuntivo)
            for rid, rtext, f in self.rules:
                if self.contradiction:
                    break

                if f.kind == 'impl':
                    key = (rid, 'mp')
                    if key not in fired_keys and eval_formula_3val(f.left, self.facts) is True:
                        lits = extract_implied_literals(f.right, True)
                        if lits:
                            fired_keys.add(key)
                            cond = format_condition_truth(f.left, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Modus Ponens', cond, lits):
                                changed = True

                elif f.kind == 'bimp':
                    # A -> B
                    key_lr = (rid, 'bimp_lr')
                    if key_lr not in fired_keys and eval_formula_3val(f.left, self.facts) is True:
                        lits = extract_implied_literals(f.right, True)
                        if lits:
                            fired_keys.add(key_lr)
                            cond = format_condition_truth(f.left, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Bicondicional (→)', cond, lits):
                                changed = True
                    # B -> A
                    key_rl = (rid, 'bimp_rl')
                    if key_rl not in fired_keys and eval_formula_3val(f.right, self.facts) is True:
                        lits = extract_implied_literals(f.left, True)
                        if lits:
                            fired_keys.add(key_rl)
                            cond = format_condition_truth(f.right, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Bicondicional (←)', cond, lits):
                                changed = True
                    # ¬A -> ¬B
                    key_nlr = (rid, 'bimp_nlr')
                    if key_nlr not in fired_keys and eval_formula_3val(f.left, self.facts) is False:
                        lits = extract_implied_literals(f.right, False)
                        if lits:
                            fired_keys.add(key_nlr)
                            cond = format_condition_truth(f.left, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Bicondicional (Contrapositiva)', cond, lits):
                                changed = True
                    # ¬B -> ¬A
                    key_nrl = (rid, 'bimp_nrl')
                    if key_nrl not in fired_keys and eval_formula_3val(f.right, self.facts) is False:
                        lits = extract_implied_literals(f.left, False)
                        if lits:
                            fired_keys.add(key_nrl)
                            cond = format_condition_truth(f.right, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Bicondicional (Contrapositiva)', cond, lits):
                                changed = True

                elif f.kind == 'or':
                    key_l = (rid, 'or_l')
                    if key_l not in fired_keys and eval_formula_3val(f.left, self.facts) is False:
                        lits = extract_implied_literals(f.right, True)
                        if lits:
                            fired_keys.add(key_l)
                            cond = format_condition_truth(f.left, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Silogismo Disyuntivo', cond, lits):
                                changed = True
                    key_r = (rid, 'or_r')
                    if key_r not in fired_keys and eval_formula_3val(f.right, self.facts) is False:
                        lits = extract_implied_literals(f.left, True)
                        if lits:
                            fired_keys.add(key_r)
                            cond = format_condition_truth(f.right, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Silogismo Disyuntivo', cond, lits):
                                changed = True

                elif f.kind == 'neg' and f.left.kind == 'and':
                    # ¬(A ∧ B) equivale a ¬A ∨ ¬B
                    key_nl = (rid, 'nand_l')
                    if key_nl not in fired_keys and eval_formula_3val(f.left.left, self.facts) is True:
                        lits = extract_implied_literals(f.left.right, False)
                        if lits:
                            fired_keys.add(key_nl)
                            cond = format_condition_truth(f.left.left, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Negación de Conjunción (De Morgan)', cond, lits):
                                changed = True
                    key_nr = (rid, 'nand_r')
                    if key_nr not in fired_keys and eval_formula_3val(f.left.right, self.facts) is True:
                        lits = extract_implied_literals(f.left.left, False)
                        if lits:
                            fired_keys.add(key_nr)
                            cond = format_condition_truth(f.left.right, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Negación de Conjunción (De Morgan)', cond, lits):
                                changed = True

            if changed or self.contradiction:
                continue

            # Pasada B: Modus Tollens (cuando ya se agotaron disparos directos)
            for rid, rtext, f in self.rules:
                if self.contradiction:
                    break
                if f.kind == 'impl':
                    key_mt = (rid, 'mt')
                    if key_mt not in fired_keys and eval_formula_3val(f.right, self.facts) is False:
                        lits = extract_implied_literals(f.left, False)
                        if lits:
                            fired_keys.add(key_mt)
                            cond = format_condition_truth(f.right, self.facts)
                            if self._apply_literals(rid, f, rtext, 'Modus Tollens', cond, lits):
                                changed = True


@dataclass
class ProofNode:
    """Nodo del árbol de demostración del Encadenamiento hacia Atrás."""
    goal_str: str
    goal_desc: str
    proved: bool
    rule_id: str = ''
    rule_formula: str = ''
    mechanism: str = ''
    detail: str = ''
    children: List['ProofNode'] = field(default_factory=list)


class BackwardChainingEngine:
    """
    Motor de Encadenamiento hacia ATRÁS (Backward Chaining / Guiado por Metas).

    Dado un objetivo (meta), busca hacia atrás qué reglas o hechos lo justifican,
    descomponiendo en submetas hasta alcanzar hechos conocidos o determinar que
    no es demostrable (o que su negación sí es demostrable / refutada).
    """

    def __init__(self, parsed_rules: List[Tuple[str, Formula]], atom_descriptions: Dict[str, str]):
        self.rules: List[Tuple[str, str, Formula]] = [
            (f'R{i+1}', txt, form) for i, (txt, form) in enumerate(parsed_rules)
        ]
        self.atom_descriptions = dict(atom_descriptions)

    def _describe_formula_target(self, f: Formula, target: bool) -> Tuple[str, str]:
        """Devuelve (etiqueta_simbolica, descripcion_natural) para (f, target)."""
        if f.kind == 'atom':
            val = 'V' if target else 'F'
            desc = self.atom_descriptions.get(f.name, f.name)
            prefix = '' if target else 'NO '
            return f'{f.name} = {val}', f'{prefix}{desc}'
        if f.kind == 'neg':
            return self._describe_formula_target(f.left, not target)
        sym = str(f) if target else f'¬({f})'
        return sym, sym

    def prove(self, formula: Formula, target: bool = True,
              visiting: Optional[frozenset] = None) -> ProofNode:
        if visiting is None:
            visiting = frozenset()

        # Desenvolver negación
        if formula.kind == 'neg':
            return self.prove(formula.left, not target, visiting)

        goal_sym, goal_desc = self._describe_formula_target(formula, target)

        # Conjunción verdadera o disyunción falsa -> nodo AND (ambas submetas)
        if (formula.kind == 'and' and target) or (formula.kind == 'or' and not target):
            sub_t = True if formula.kind == 'and' else False
            left_p = self.prove(formula.left, sub_t, visiting)
            right_p = self.prove(formula.right, sub_t, visiting)
            ok = left_p.proved and right_p.proved
            mech = 'Conjunción (Ambas submetas)' if formula.kind == 'and' else 'De Morgan ¬(A∨B)'
            return ProofNode(
                goal_str=goal_sym,
                goal_desc=goal_desc,
                proved=ok,
                mechanism=mech,
                detail='Ambas submetas demostradas.' if ok else 'No se pudieron demostrar todas las submetas.',
                children=[left_p, right_p]
            )

        # Disyunción verdadera o conjunción falsa -> nodo OR (cualquiera de las dos)
        if (formula.kind == 'or' and target) or (formula.kind == 'and' and not target):
            sub_t = True if formula.kind == 'or' else False
            left_p = self.prove(formula.left, sub_t, visiting)
            if left_p.proved:
                return ProofNode(
                    goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                    mechanism='Disyunción (Al menos una)',
                    detail='Se demostró la primera alternativa.',
                    children=[left_p]
                )
            right_p = self.prove(formula.right, sub_t, visiting)
            if right_p.proved:
                return ProofNode(
                    goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                    mechanism='Disyunción (Al menos una)',
                    detail='Se demostró la segunda alternativa.',
                    children=[right_p]
                )
            return ProofNode(
                goal_str=goal_sym, goal_desc=goal_desc, proved=False,
                mechanism='Disyunción',
                detail='Ninguna de las alternativas pudo demostrarse.',
                children=[left_p, right_p]
            )

        # Implicación A → B como meta directa
        if formula.kind == 'impl' and target:
            right_p = self.prove(formula.right, True, visiting)
            if right_p.proved:
                return ProofNode(
                    goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                    mechanism='Consecuente Verdadero',
                    detail='El consecuente es verdadero, por lo tanto la implicación se cumple.',
                    children=[right_p]
                )
            left_p = self.prove(formula.left, False, visiting)
            if left_p.proved:
                return ProofNode(
                    goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                    mechanism='Antecedente Falso',
                    detail='El antecedente es falso, por lo tanto la implicación se cumple.',
                    children=[left_p]
                )
            return ProofNode(
                goal_str=goal_sym, goal_desc=goal_desc, proved=False,
                mechanism='Implicación', detail='No se pudo demostrar ni el consecuente ni la falsedad del antecedente.',
                children=[left_p, right_p]
            )

        # Caso base principal: Literal atómico (atom, target)
        if formula.kind == 'atom':
            key = (formula.name, target)
            if key in visiting:
                return ProofNode(
                    goal_str=goal_sym, goal_desc=goal_desc, proved=False,
                    mechanism='Ciclo evitado',
                    detail=f"Referencia circular al intentar demostrar {goal_sym}."
                )
            next_vis = visiting | {key}

            # 1) Verificar si existe como Hecho Directo en la KB
            for rid, rtext, rf in self.rules:
                init_lits = extract_implied_literals(rf, True)
                if init_lits and key in init_lits:
                    return ProofNode(
                        goal_str=goal_sym,
                        goal_desc=goal_desc,
                        proved=True,
                        rule_id=rid,
                        rule_formula=str(rf),
                        mechanism='Hecho Directo',
                        detail=f"Hecho confirmado directamente en la Base de Conocimiento ({rid}: {rf})."
                    )

            failed_attempts: List[ProofNode] = []

            # 2) Buscar reglas que concluyan `key` por Modus Ponens / Bicondicional / Disyunción
            for rid, rtext, rf in self.rules:
                if rf.kind == 'impl':
                    concl = extract_implied_literals(rf.right, True)
                    if concl and key in concl:
                        sub = self.prove(rf.left, True, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym,
                                goal_desc=goal_desc,
                                proved=True,
                                rule_id=rid,
                                rule_formula=str(rf),
                                mechanism='Modus Ponens',
                                detail=f"La regla {rid} ({rf}) concluye {goal_sym} al demostrarse la submeta antecedente.",
                                children=[sub]
                            )
                        failed_attempts.append(ProofNode(
                            goal_str=goal_sym, goal_desc=goal_desc, proved=False,
                            rule_id=rid, rule_formula=str(rf), mechanism='Intento Modus Ponens',
                            detail=f"Se intentó usar {rid} ({rf}), pero falló la submeta.",
                            children=[sub]
                        ))

                elif rf.kind == 'bimp':
                    checks = [
                        (rf.right, True,  rf.left,  True,  'Bicondicional (→)'),
                        (rf.left,  True,  rf.right, True,  'Bicondicional (←)'),
                        (rf.right, False, rf.left,  False, 'Bicondicional (¬→¬)'),
                        (rf.left,  False, rf.right, False, 'Bicondicional (¬←¬)'),
                    ]
                    for concl_f, concl_t, req_f, req_t, mech_name in checks:
                        concl = extract_implied_literals(concl_f, concl_t)
                        if concl and key in concl:
                            sub = self.prove(req_f, req_t, next_vis)
                            if sub.proved:
                                return ProofNode(
                                    goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                                    rule_id=rid, rule_formula=str(rf), mechanism=mech_name,
                                    detail=f"La regla bicondicional {rid} ({rf}) justifica {goal_sym}.",
                                    children=[sub]
                                )
                            failed_attempts.append(sub)

                elif rf.kind == 'or':
                    concl_r = extract_implied_literals(rf.right, True)
                    if concl_r and key in concl_r:
                        sub = self.prove(rf.left, False, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                                rule_id=rid, rule_formula=str(rf), mechanism='Silogismo Disyuntivo',
                                detail=f"Por {rid} ({rf}), al ser falso el primer término se concluye {goal_sym}.",
                                children=[sub]
                            )
                    concl_l = extract_implied_literals(rf.left, True)
                    if concl_l and key in concl_l:
                        sub = self.prove(rf.right, False, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                                rule_id=rid, rule_formula=str(rf), mechanism='Silogismo Disyuntivo',
                                detail=f"Por {rid} ({rf}), al ser falso el segundo término se concluye {goal_sym}.",
                                children=[sub]
                            )

                elif rf.kind == 'neg' and rf.left.kind == 'and':
                    concl_nr = extract_implied_literals(rf.left.right, False)
                    if concl_nr and key in concl_nr:
                        sub = self.prove(rf.left.left, True, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                                rule_id=rid, rule_formula=str(rf), mechanism='De Morgan ¬(A∧B)',
                                detail=f"Por {rid} ({rf}), al cumplirse el primer término el segundo debe ser falso ({goal_sym}).",
                                children=[sub]
                            )
                    concl_nl = extract_implied_literals(rf.left.left, False)
                    if concl_nl and key in concl_nl:
                        sub = self.prove(rf.left.right, True, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym, goal_desc=goal_desc, proved=True,
                                rule_id=rid, rule_formula=str(rf), mechanism='De Morgan ¬(A∧B)',
                                detail=f"Por {rid} ({rf}), al cumplirse el segundo término el primero debe ser falso ({goal_sym}).",
                                children=[sub]
                            )

            # 3) Buscar reglas aplicables por Modus Tollens (A → B concluye ¬A si ¬B)
            for rid, rtext, rf in self.rules:
                if rf.kind == 'impl':
                    concl_mt = extract_implied_literals(rf.left, False)
                    if concl_mt and key in concl_mt:
                        sub = self.prove(rf.right, False, next_vis)
                        if sub.proved:
                            return ProofNode(
                                goal_str=goal_sym,
                                goal_desc=goal_desc,
                                proved=True,
                                rule_id=rid,
                                rule_formula=str(rf),
                                mechanism='Modus Tollens',
                                detail=f"Por contraposición en {rid} ({rf}), al ser falso el consecuente se demuestra {goal_sym}.",
                                children=[sub]
                            )
                        failed_attempts.append(ProofNode(
                            goal_str=goal_sym, goal_desc=goal_desc, proved=False,
                            rule_id=rid, rule_formula=str(rf), mechanism='Intento Modus Tollens',
                            detail=f"Se intentó contraposición en {rid} ({rf}), pero no se demostró la falsedad del consecuente.",
                            children=[sub]
                        ))

            return ProofNode(
                goal_str=goal_sym,
                goal_desc=goal_desc,
                proved=False,
                mechanism='Sin soporte',
                detail=f"No hay hechos ni reglas suficientes para demostrar {goal_sym} ({goal_desc}).",
                children=failed_attempts
            )

        return ProofNode(
            goal_str=goal_sym, goal_desc=goal_desc, proved=False,
            mechanism='No soportado', detail='Tipo de meta no soportado directamente.'
        )

    def evaluate_goal(self, goal_formula: Formula) -> dict:
        """
        Evalúa la meta y, si falla, comprueba si su negación es demostrable (refutada).
        """
        proof = self.prove(goal_formula, True)
        if proof.proved:
            return {
                'status': 'DEMOSTRADA',
                'proof': proof,
                'opposite_proof': None
            }

        opposite = self.prove(goal_formula, False)
        if opposite.proved:
            return {
                'status': 'REFUTADA',
                'proof': proof,
                'opposite_proof': opposite
            }

        return {
            'status': 'NO_DEMOSTRABLE',
            'proof': proof,
            'opposite_proof': None
        }


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 4C: ASISTENTE DE VOZ (SpeechRecognition + pyttsx3)
# ─────────────────────────────────────────────────────────────────────────────

class VoiceAssistant:
    """
    Controlador de Voz bidireccional para Windows/Desktop:
      - Voz -> Texto (STT): SpeechRecognition con micrófono (Google es-MX).
      - Texto -> Voz (TTS): SAPI5 nativo (win32com) o pyttsx3 sin caché singleton
        en hilo dedicado para garantizar que todas las lecturas consecutivas suenen.
    """

    def __init__(self, root: tk.Tk, on_status_change=None):
        self.root = root
        self.on_status_change = on_status_change
        self._tts_queue: queue.Queue = queue.Queue()
        self._interrupt_event = threading.Event()
        self._listening = False

        if self.tts_available():
            t = threading.Thread(target=self._tts_worker, daemon=True)
            t.start()

    @staticmethod
    def stt_available() -> bool:
        return (sr is not None) and (_HAS_PYAUDIO or (sd is not None))

    @staticmethod
    def _rms_int16(raw_bytes: bytes) -> float:
        """Calcula energía RMS de un bloque PCM 16-bit mono sin dependencias extra."""
        samples = array.array('h')
        samples.frombytes(raw_bytes)
        if not samples:
            return 0.0
        return math.sqrt(sum(s * s for s in samples) / len(samples))

    def _listen_with_sounddevice(self, timeout: float = 6.0, phrase_time_limit: float = 12.0):
        """Captura audio del micrófono usando sounddevice cuando PyAudio no está disponible."""
        sample_rate = 16000
        block_size = 1600  # 100 ms por bloque
        block_dur = block_size / sample_rate

        with sd.RawInputStream(samplerate=sample_rate, channels=1, dtype='int16', blocksize=block_size) as stream:
            # 1) Calibrar ruido ambiente (0.4 s)
            ambient_rms = []
            for _ in range(4):
                data, _ = stream.read(block_size)
                ambient_rms.append(self._rms_int16(bytes(data)))
            threshold = max(250.0, (sum(ambient_rms) / len(ambient_rms)) * 2.2)

            # 2) Esperar inicio de voz hasta `timeout`
            pre_buffer: List[bytes] = []
            speech_started = False
            waited = 0.0
            while waited < timeout:
                data, _ = stream.read(block_size)
                raw = bytes(data)
                pre_buffer.append(raw)
                if len(pre_buffer) > 3:
                    pre_buffer.pop(0)
                if self._rms_int16(raw) > threshold:
                    speech_started = True
                    break
                waited += block_dur

            if not speech_started:
                raise sr.WaitTimeoutError('Tiempo de espera agotado esperando voz.')

            # 3) Grabar hasta detectar pausa de 0.9 s o alcanzar `phrase_time_limit`
            frames = list(pre_buffer)
            silent_time = 0.0
            recorded_time = 0.0
            while recorded_time < phrase_time_limit:
                data, _ = stream.read(block_size)
                raw = bytes(data)
                frames.append(raw)
                recorded_time += block_dur
                if self._rms_int16(raw) > threshold:
                    silent_time = 0.0
                else:
                    silent_time += block_dur
                    if silent_time >= 0.9 and recorded_time >= 0.6:
                        break

        return sr.AudioData(b''.join(frames), sample_rate, 2)

    @staticmethod
    def tts_available() -> bool:
        return (win32_client is not None) or (pyttsx3 is not None)

    def _notify_status(self, text: str, color_key: str = 'info'):
        if self.on_status_change:
            try:
                self.root.after(0, lambda t=text, c=color_key: self.on_status_change(t, c))
            except Exception:
                pass

    @staticmethod
    def _pick_sapi_voice(speaker):
        """Selecciona la mejor voz en español disponible en SAPI5."""
        try:
            voices = speaker.GetVoices()
            fallback_es = None
            for v in voices:
                desc = v.GetDescription().lower()
                vid = v.Id.lower()
                if 'sabina' in desc or 'es-mx' in vid:
                    return v
                if 'helena' in desc or 'spanish' in desc or 'es-' in vid:
                    fallback_es = v
            return fallback_es
        except Exception:
            return None

    def _tts_worker(self):
        """Hilo dedicado para sintetizar voz sin bloquear la GUI de Tkinter."""
        if pythoncom is not None:
            pythoncom.CoInitialize()

        sapi_speaker = None
        if win32_client is not None:
            try:
                sapi_speaker = win32_client.Dispatch('SAPI.SpVoice')
                voice = self._pick_sapi_voice(sapi_speaker)
                if voice is not None:
                    sapi_speaker.Voice = voice
                sapi_speaker.Volume = 100
                sapi_speaker.Rate = 1
            except Exception as e:
                print(f'Aviso SAPI5 init: {e}')
                sapi_speaker = None

        try:
            while True:
                text = self._tts_queue.get()
                if text is None:
                    break

                self._interrupt_event.clear()
                self._notify_status('🔊 Hablando...', 'accent_light')
                try:
                    if sapi_speaker is not None:
                        # SVSFlagsAsync=1 | SVSFPurgeBeforeSpeak=2 -> permite interrumpir limpio
                        sapi_speaker.Speak(text, 1 | 2)
                        while not sapi_speaker.WaitUntilDone(100):
                            if self._interrupt_event.is_set():
                                sapi_speaker.Speak('', 1 | 2)
                                break
                    elif pyttsx3 is not None:
                        # Limpiar caché interna de pyttsx3 para evitar que se silencie tras la 1a lectura
                        if hasattr(pyttsx3, '_activeEngines'):
                            pyttsx3._activeEngines.clear()
                        engine = pyttsx3.init('sapi5')
                        selected_voice = None
                        for v in engine.getProperty('voices'):
                            vid = v.id.lower()
                            vname = v.name.lower()
                            if 'es-mx' in vid or 'sabina' in vname:
                                selected_voice = v.id
                                break
                            if 'es-' in vid or 'spanish' in vname or 'helena' in vname:
                                selected_voice = v.id
                        if selected_voice:
                            engine.setProperty('voice', selected_voice)
                        engine.setProperty('volume', 1.0)
                        engine.setProperty('rate', 172)
                        engine.say(text)
                        engine.runAndWait()
                        del engine
                        if hasattr(pyttsx3, '_activeEngines'):
                            pyttsx3._activeEngines.clear()
                except Exception as e:
                    print(f'Aviso TTS: {e}')
                    self._notify_status('⚠️ Error de audio TTS', 'warning')
                finally:
                    self._notify_status('🎙 Voz lista', 'text_dim')
                    self._tts_queue.task_done()
        finally:
            if pythoncom is not None:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    @staticmethod
    def _clean_for_speech(text: str) -> str:
        """Convierte símbolos lógicos en texto natural para lectura fluida en español."""
        clean = text
        clean = clean.replace('→', ' implica ').replace('↔', ' si y solo si ')
        clean = clean.replace('∧', ' y ').replace('∨', ' o ').replace('¬', ' no ')
        clean = re.sub(r'\bes\s+V\b', 'es verdadero', clean)
        clean = re.sub(r'\bes\s+F\b', 'es falso', clean)
        clean = re.sub(r'=\s*V\b', ' es verdadero', clean)
        clean = re.sub(r'=\s*F\b', ' es falso', clean)
        clean = re.sub(r'\bR(\d+)\b', r'Regla \1', clean)
        clean = re.sub(r'\s+', ' ', clean).strip()
        return clean

    def speak(self, text: str, interrupt: bool = True):
        """Encola un texto en español para ser pronunciado en voz alta."""
        if not self.tts_available() or not text.strip():
            return
        clean = self._clean_for_speech(text)

        if interrupt:
            self._interrupt_event.set()
            while not self._tts_queue.empty():
                try:
                    self._tts_queue.get_nowait()
                    self._tts_queue.task_done()
                except queue.Empty:
                    break
        self._tts_queue.put(clean)

    def listen_async(self, on_result, on_error):
        """Escucha el micrófono en segundo plano y devuelve texto reconocido en español."""
        if sr is None:
            on_error(
                'La librería SpeechRecognition no está instalada.\n'
                'Instala las dependencias con: pip install -r requirements.txt'
            )
            return

        if not _HAS_PYAUDIO and sd is None:
            on_error(
                'Falta el controlador de micrófono (PyAudio o sounddevice).\n'
                'Instálalo con: pip install sounddevice  (o pip install PyAudio)'
            )
            return

        if self._listening:
            on_error('El micrófono ya está escuchando. Habla ahora...')
            return

        self._listening = True
        self._notify_status('🎙 Escuchando micrófono...', 'warning')

        def worker():
            try:
                recognizer = sr.Recognizer()
                recognizer.pause_threshold = 0.8
                if _HAS_PYAUDIO:
                    with sr.Microphone() as source:
                        recognizer.adjust_for_ambient_noise(source, duration=0.45)
                        audio = recognizer.listen(source, timeout=6, phrase_time_limit=12)
                else:
                    audio = self._listen_with_sounddevice(timeout=6.0, phrase_time_limit=12.0)

                self._notify_status('⏳ Procesando voz...', 'info')
                text = recognizer.recognize_google(audio, language='es-MX')
                self.root.after(0, lambda t=text: on_result(t))
            except sr.WaitTimeoutError:
                self.root.after(0, lambda: on_error('No se detectó audio a tiempo. Intenta hablar más cerca del micrófono.'))
            except sr.UnknownValueError:
                self.root.after(0, lambda: on_error('No pude entender lo que dijiste. Intenta hablar con mayor claridad.'))
            except sr.RequestError as e:
                self.root.after(0, lambda err=str(e): on_error(f'Error de red con el servicio de voz: {err}'))
            except Exception as e:
                self.root.after(0, lambda err=str(e): on_error(f'No se pudo acceder al micrófono: {err}'))
            finally:
                self._listening = False
                self._notify_status('🎙 Voz lista', 'text_dim')

        threading.Thread(target=worker, daemon=True).start()


# ─────────────────────────────────────────────────────────────────────────────
#  MÓDULO 5: INTERFAZ GRÁFICA (GUI) CON PERSISTENCIA, INFERENCIA Y VOZ
# ─────────────────────────────────────────────────────────────────────────────

COLORS = {
    'bg_main':      '#1E1E2E',
    'bg_panel':     '#2A2A3E',
    'bg_input':     '#13131F',
    'bg_tree':      '#161625',
    'node_bg':      '#24273A',
    'node_border':  '#494D64',
    'accent':       '#7C3AED',
    'accent_light': '#A855F7',
    'success':      '#10B981',
    'danger':       '#EF4444',
    'warning':      '#F59E0B',
    'info':         '#38BDF8',
    'text_main':    '#E2E8F0',
    'text_dim':     '#94A3B8',
    'text_code':    '#A5F3FC',
    'border':       '#374151',
    'btn_bg':       '#7C3AED',
    'btn_hover':    '#6D28D9',
    'btn_text':     '#FFFFFF',
}

# Archivo de guardado automático
SAVE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tableaux_saved_data.json')

PRESET_EXAMPLES = {
    'Caso Prueba (Implicación + Negación)': (
        'Si es de día, entonces voy a trabajar\n'
        'Si llueve, entonces no voy a trabajar\n'
        'Es de día'
    ),
    'Cadena de Reglas (3 pasos)': (
        'Si estudio mucho, entonces apruebo el examen\n'
        'Si apruebo el examen, entonces paso el semestre\n'
        'Si paso el semestre, entonces voy de vacaciones\n'
        'Estudio mucho'
    ),
    'Contradicción Directa': 'Hace sol y no hace sol',
    'Disyunción (O)': 'Juan estudia o María trabaja\nJuan no estudia',
    'Bicondicional (Si y solo si)': 'Hay luz si y solo si hay electricidad\nHay electricidad',
    'Regla Alfa (Conjunción Y)': 'Está nublado y hace frío\nSi hace frío, entonces llevo abrigo'
}


class TableauxGUI:
    """
    Interfaz Gráfica completa: Tableaux Semánticos, Encadenamiento Adelante/Atrás,
    Asistente de Voz (STT + TTS) y Persistencia de Sesión.
    """

    def __init__(self, root: tk.Tk):
        self.root = root
        self.saved_cases: Dict[str, str] = {}
        self.last_text: str = ''
        self.last_goal: str = '¿voy a trabajar?'
        self.auto_voice_var = tk.BooleanVar(value=True)

        # Estado de la última ejecución lógica
        self.current_parser: Optional[NLPParser] = None
        self.current_parsed: List[Tuple[str, Formula]] = []
        self.current_engine: Optional[TableauxEngine] = None
        self.current_forward: Optional[ForwardChainingEngine] = None
        self.current_backward_result: Optional[dict] = None

        self._load_storage()
        self._configure_root()
        self._define_fonts()
        self._define_styles()

        self.voice = VoiceAssistant(self.root, on_status_change=self._update_voice_status)
        self._build_ui()

        # Vincular evento de cierre para auto-guardar
        self.root.protocol("WM_DELETE_WINDOW", self._on_close_window)

    def _configure_root(self):
        self.root.title('Sistema Experto — Tableaux Semánticos, Inferencia y Voz')
        self.root.geometry('1420x900')
        self.root.minsize(980, 720)
        self.root.configure(bg=COLORS['bg_main'])

    def _define_fonts(self):
        self.font_title   = font.Font(family='Segoe UI', size=15, weight='bold')
        self.font_header  = font.Font(family='Segoe UI', size=11, weight='bold')
        self.font_body    = font.Font(family='Segoe UI', size=10)
        self.font_code    = font.Font(family='Consolas', size=11)
        self.font_code_sm = font.Font(family='Consolas', size=9)
        self.font_result  = font.Font(family='Consolas', size=12, weight='bold')

    def _define_styles(self):
        style = ttk.Style(self.root)
        style.theme_use('clam')

        style.configure('.',
            background=COLORS['bg_panel'],
            foreground=COLORS['text_main'],
            bordercolor=COLORS['border'],
            troughcolor=COLORS['bg_main'],
            selectbackground=COLORS['accent'],
            selectforeground='white'
        )

        style.configure('Tableau.Treeview',
            background=COLORS['bg_tree'],
            foreground=COLORS['text_main'],
            fieldbackground=COLORS['bg_tree'],
            rowheight=28,
            font=('Consolas', 10)
        )
        style.configure('Tableau.Treeview.Heading',
            background=COLORS['accent'],
            foreground='white',
            font=('Segoe UI', 10, 'bold'),
            relief='flat'
        )
        style.map('Tableau.Treeview',
            background=[('selected', COLORS['accent_light'])],
            foreground=[('selected', 'white')]
        )

        style.configure('TNotebook',
            background=COLORS['bg_main'],
            tabmargins=[2, 5, 2, 0]
        )
        style.configure('TNotebook.Tab',
            background=COLORS['bg_panel'],
            foreground=COLORS['text_dim'],
            padding=[12, 6],
            font=('Segoe UI', 9, 'bold')
        )
        style.map('TNotebook.Tab',
            background=[('selected', COLORS['accent'])],
            foreground=[('selected', 'white')]
        )

        style.configure('TScrollbar',
            background=COLORS['bg_panel'],
            troughcolor=COLORS['bg_main'],
            arrowcolor=COLORS['text_dim']
        )
        style.configure('TSeparator', background=COLORS['border'])

        style.configure('TCombobox',
            fieldbackground=COLORS['bg_input'],
            background=COLORS['bg_panel'],
            foreground=COLORS['text_main'],
            arrowcolor=COLORS['accent_light']
        )

    # ── Manejo de Persistencia (Guardar / Cargar) ────────────────────────────

    def _load_storage(self):
        """Carga el estado guardado desde tableaux_saved_data.json."""
        self.saved_cases = dict(PRESET_EXAMPLES)
        self.last_text = PRESET_EXAMPLES['Caso Prueba (Implicación + Negación)']

        if os.path.exists(SAVE_FILE):
            try:
                with open(SAVE_FILE, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    user_cases = data.get('cases', {})
                    self.saved_cases.update(user_cases)
                    saved_last = data.get('last_text', '')
                    if saved_last.strip():
                        self.last_text = saved_last
                    saved_goal = data.get('last_goal', '')
                    if saved_goal.strip():
                        self.last_goal = saved_goal
                    self.auto_voice_var.set(data.get('auto_voice', True))
            except Exception as e:
                print(f"Aviso: No se pudo cargar archivo de guardado ({e})")

    def _save_storage(self):
        """Guarda permanentemente los casos, texto activo y meta."""
        try:
            current_txt = self.input_text.get('1.0', 'end').strip()
            current_goal = self.goal_var.get().strip() if hasattr(self, 'goal_var') else self.last_goal
            data_to_save = {
                'last_text': current_txt,
                'last_goal': current_goal,
                'auto_voice': bool(self.auto_voice_var.get()),
                'cases': self.saved_cases
            }
            with open(SAVE_FILE, 'w', encoding='utf-8') as f:
                json.dump(data_to_save, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Aviso: Error al auto-guardar datos ({e})")

    def _on_close_window(self):
        self._save_storage()
        self.root.destroy()

    # ── Construcción de la UI ─────────────────────────────────────────────────

    def _build_ui(self):
        self._build_header()
        self._build_main_layout()

    def _build_header(self):
        header = tk.Frame(self.root, bg=COLORS['accent'], height=56)
        header.pack(fill='x', side='top')
        header.pack_propagate(False)

        tk.Label(
            header,
            text='🌳  Sistema Experto: Tableaux Semánticos, Inferencia y Voz',
            font=self.font_title,
            bg=COLORS['accent'],
            fg='white',
            padx=18
        ).pack(side='left', pady=10)

        right_hdr = tk.Frame(header, bg=COLORS['accent'])
        right_hdr.pack(side='right', padx=14)

        self.voice_status_lbl = tk.Label(
            right_hdr,
            text='🎙 Voz lista' if VoiceAssistant.stt_available() else '🎙 Voz (sin STT)',
            font=('Segoe UI', 9, 'bold'),
            bg='#5B21B6',
            fg='#EDE9FE',
            padx=10, pady=4
        )
        self.voice_status_lbl.pack(side='left', padx=(0, 10))

        voice_chk = tk.Checkbutton(
            right_hdr,
            text='🔊 Respuesta en Voz',
            variable=self.auto_voice_var,
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['accent'],
            fg='white',
            selectcolor='#5B21B6',
            activebackground=COLORS['accent'],
            activeforeground='white',
            command=self._save_storage
        )
        voice_chk.pack(side='left', padx=(0, 8))

        test_tts_btn = tk.Button(
            right_hdr,
            text='🔊 Probar Voz',
            font=('Segoe UI', 9, 'bold'),
            bg='#5B21B6',
            fg='white',
            activebackground='#6D28D9',
            activeforeground='white',
            relief='flat', bd=0, padx=8, pady=3,
            cursor='hand2',
            command=lambda: self.voice.speak('La salida de voz en español está funcionando correctamente.')
        )
        test_tts_btn.pack(side='left', padx=(0, 10))

        tk.Label(
            right_hdr,
            text='💾 Auto-guardado',
            font=self.font_body,
            bg=COLORS['accent'],
            fg='#DDD6FE'
        ).pack(side='left')

    def _update_voice_status(self, text: str, color_key: str = 'text_dim'):
        if hasattr(self, 'voice_status_lbl'):
            fg = '#FDE68A' if color_key == 'warning' else '#EDE9FE'
            bg = '#B45309' if color_key == 'warning' else '#5B21B6'
            self.voice_status_lbl.configure(text=text, fg=fg, bg=bg)

    def _build_main_layout(self):
        container = tk.Frame(self.root, bg=COLORS['bg_main'])
        container.pack(fill='both', expand=True, padx=10, pady=10)

        # Panel izquierdo (entrada + voz)
        left_panel = tk.Frame(container, bg=COLORS['bg_panel'], width=390)
        left_panel.pack(side='left', fill='y', padx=(0, 8))
        left_panel.pack_propagate(False)
        self._build_input_panel(left_panel)

        # Panel derecho (resultados con tabs)
        right_panel = tk.Frame(container, bg=COLORS['bg_main'])
        right_panel.pack(side='left', fill='both', expand=True)
        self._build_results_panel(right_panel)

    def _build_input_panel(self, parent: tk.Frame):
        self._section_label(parent, '📁  Selector de Textos y Casos')

        sel_frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        sel_frame.pack(fill='x', padx=10, pady=(4, 6))

        self.case_var = tk.StringVar()
        self.combo_cases = ttk.Combobox(
            sel_frame,
            textvariable=self.case_var,
            state='readonly',
            font=('Segoe UI', 9)
        )
        self._refresh_combobox_values()
        self.combo_cases.pack(side='left', fill='x', expand=True, padx=(0, 4))
        self.combo_cases.bind('<<ComboboxSelected>>', self._on_case_selected)

        save_btn = tk.Button(
            sel_frame,
            text='💾 Guardar',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['accent'],
            fg='white',
            activebackground=COLORS['accent_light'],
            activeforeground='white',
            relief='flat',
            bd=0,
            padx=8, pady=4,
            cursor='hand2',
            command=self._on_save_case_dialog
        )
        save_btn.pack(side='left')

        del_btn = tk.Button(
            sel_frame,
            text='✕',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['bg_input'],
            fg=COLORS['danger'],
            activebackground=COLORS['border'],
            activeforeground=COLORS['danger'],
            relief='flat',
            bd=0,
            padx=6, pady=4,
            cursor='hand2',
            command=self._on_delete_case
        )
        del_btn.pack(side='left', padx=(4, 0))

        ttk.Separator(parent, orient='horizontal').pack(fill='x', pady=6, padx=10)

        self._section_label(parent, '📝  Base de Conocimiento (Reglas y Hechos)')

        instr = (
            'Escribe o dicta reglas en español (una por línea o con punto).\n'
            'Conectores: "no", "y", "o", "si... entonces", "si y solo si".'
        )
        tk.Label(
            parent, text=instr,
            font=('Segoe UI', 9), bg=COLORS['bg_panel'],
            fg=COLORS['text_dim'], justify='left', padx=12, pady=2,
            wraplength=355
        ).pack(fill='x')

        # Área de texto
        txt_frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        txt_frame.pack(fill='both', expand=True, padx=10, pady=(6, 4))

        self.input_text = tk.Text(
            txt_frame,
            font=self.font_code,
            bg=COLORS['bg_input'],
            fg=COLORS['text_main'],
            insertbackground=COLORS['accent_light'],
            selectbackground=COLORS['accent'],
            relief='flat',
            bd=6,
            padx=10, pady=10,
            wrap='word',
            height=11
        )
        self.input_text.pack(side='left', fill='both', expand=True)

        scrollbar_in = ttk.Scrollbar(txt_frame, command=self.input_text.yview)
        scrollbar_in.pack(side='right', fill='y')
        self.input_text.configure(yscrollcommand=scrollbar_in.set)

        self.input_text.insert('1.0', self.last_text)
        self.input_text.bind('<KeyRelease>', lambda e: self._save_storage())

        # Barra de Dictado por Voz para KB
        voice_kb_bar = tk.Frame(parent, bg=COLORS['bg_panel'])
        voice_kb_bar.pack(fill='x', padx=10, pady=(2, 6))

        dictate_rule_btn = tk.Button(
            voice_kb_bar,
            text='🎤 Dictar Regla / Hecho',
            font=('Segoe UI', 9, 'bold'),
            bg='#0F766E',
            fg='white',
            activebackground='#0D9488',
            activeforeground='white',
            relief='flat', bd=0,
            padx=10, pady=6,
            cursor='hand2',
            command=self._on_dictate_kb
        )
        dictate_rule_btn.pack(side='left', fill='x', expand=True, padx=(0, 4))

        voice_cmd_btn = tk.Button(
            voice_kb_bar,
            text='🎤 Preguntar Meta (Voz)',
            font=('Segoe UI', 9, 'bold'),
            bg='#1D4ED8',
            fg='white',
            activebackground='#2563EB',
            activeforeground='white',
            relief='flat', bd=0,
            padx=10, pady=6,
            cursor='hand2',
            command=self._on_voice_ask_goal
        )
        voice_cmd_btn.pack(side='right', fill='x', expand=True)

        ttk.Separator(parent, orient='horizontal').pack(fill='x', pady=6, padx=10)

        # Botón de análisis completo
        btn = tk.Button(
            parent,
            text='⚡  Analizar Base de Conocimiento',
            font=self.font_header,
            bg=COLORS['btn_bg'],
            fg=COLORS['btn_text'],
            activebackground=COLORS['btn_hover'],
            activeforeground='white',
            relief='flat',
            bd=0,
            padx=16, pady=11,
            cursor='hand2',
            command=self._on_analyze
        )
        btn.pack(fill='x', padx=10, pady=(0, 4))
        btn.bind('<Enter>', lambda e: btn.configure(bg=COLORS['btn_hover']))
        btn.bind('<Leave>', lambda e: btn.configure(bg=COLORS['btn_bg']))

        btn_bar = tk.Frame(parent, bg=COLORS['bg_panel'])
        btn_bar.pack(fill='x', padx=10, pady=(0, 8))

        clear_btn = tk.Button(
            btn_bar,
            text='🗑  Limpiar',
            font=self.font_body,
            bg=COLORS['bg_input'],
            fg=COLORS['text_dim'],
            activebackground=COLORS['border'],
            activeforeground=COLORS['text_main'],
            relief='flat',
            bd=0,
            padx=10, pady=5,
            cursor='hand2',
            command=self._on_clear
        )
        clear_btn.pack(side='left', fill='x', expand=True, padx=(0, 4))

        quick_save_btn = tk.Button(
            btn_bar,
            text='💾  Guardar Ahora',
            font=self.font_body,
            bg=COLORS['bg_input'],
            fg=COLORS['info'],
            activebackground=COLORS['border'],
            activeforeground=COLORS['info'],
            relief='flat',
            bd=0,
            padx=10, pady=5,
            cursor='hand2',
            command=self._manual_quick_save
        )
        quick_save_btn.pack(side='right', fill='x', expand=True)

    def _refresh_combobox_values(self):
        names = list(self.saved_cases.keys())
        self.combo_cases['values'] = names
        if names:
            self.combo_cases.set('Seleccionar o cargar texto...')

    def _on_case_selected(self, event=None):
        selected_name = self.case_var.get()
        if selected_name in self.saved_cases:
            self.input_text.delete('1.0', 'end')
            self.input_text.insert('1.0', self.saved_cases[selected_name])
            self._save_storage()

    def _on_save_case_dialog(self):
        current_text = self.input_text.get('1.0', 'end').strip()
        if not current_text:
            messagebox.showwarning("Texto vacío", "Escribe algunas reglas antes de guardarlas.")
            return

        name = simpledialog.askstring(
            "Guardar Caso",
            "Introduce un nombre para este caso o base de conocimiento:",
            parent=self.root
        )
        if name and name.strip():
            name = name.strip()
            self.saved_cases[name] = current_text
            self._save_storage()
            self._refresh_combobox_values()
            self.case_var.set(name)
            messagebox.showinfo("Guardado", f"Caso '{name}' guardado correctamente.")

    def _on_delete_case(self):
        selected_name = self.case_var.get()
        if not selected_name or selected_name not in self.saved_cases:
            messagebox.showwarning("Selección", "Selecciona un caso de la lista para eliminar.")
            return

        if selected_name in PRESET_EXAMPLES:
            messagebox.showwarning("Protegido", "Los ejemplos predeterminados no se pueden eliminar.")
            return

        if messagebox.askyesno("Eliminar", f"¿Deseas eliminar el caso '{selected_name}'?"):
            del self.saved_cases[selected_name]
            self._save_storage()
            self._refresh_combobox_values()
            messagebox.showinfo("Eliminado", f"El caso '{selected_name}' ha sido eliminado.")

    def _manual_quick_save(self):
        self._save_storage()
        messagebox.showinfo("Guardado", "Estado y texto actual guardados en disco correctamente.")

    def _build_results_panel(self, parent: tk.Frame):
        notebook = ttk.Notebook(parent, style='TNotebook')
        notebook.pack(fill='both', expand=True)

        # Tab 1: Árbol Tableau Semántico (Visual)
        tab_tree = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_tree, text='🌿  Árbol Semántico')
        self._build_tree_tab(tab_tree)

        # Tab 2: Encadenamiento hacia Adelante
        tab_forward = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_forward, text='⏩  Enc. Adelante')
        self._build_forward_tab(tab_forward)

        # Tab 3: Encadenamiento hacia Atrás (Metas)
        tab_backward = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_backward, text='⏪  Enc. Atrás (Metas)')
        self._build_backward_tab(tab_backward)

        # Tab 4: Fórmulas y Reglas con tipo de Conector
        tab_formulas = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_formulas, text='📐  Fórmulas')
        self._build_formulas_tab(tab_formulas)

        # Tab 5: Pasos Explicativos de Tableau
        tab_steps = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_steps, text='📋  Pasos Tableau')
        self._build_steps_tab(tab_steps)

        # Tab 6: Átomos
        tab_atoms = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_atoms, text='🔤  Átomos')
        self._build_atoms_tab(tab_atoms)

        # Tab 7: Resultados
        tab_result = tk.Frame(notebook, bg=COLORS['bg_panel'])
        notebook.add(tab_result, text='✅  Modelos')
        self._build_result_tab(tab_result)

        self.notebook = notebook

    # ── Pestaña: Encadenamiento hacia Adelante ───────────────────────────────

    def _build_forward_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Encadenamiento hacia Adelante (Guiado por Datos)')

        top_bar = tk.Frame(parent, bg=COLORS['bg_panel'])
        top_bar.pack(fill='x', padx=14, pady=(2, 6))

        tk.Label(
            top_bar,
            text='A partir de los hechos iniciales, dispara reglas en orden para deducir todas las conclusiones posibles.',
            font=self.font_body, bg=COLORS['bg_panel'],
            fg=COLORS['text_dim']
        ).pack(side='left')

        speak_fwd_btn = tk.Button(
            top_bar,
            text='🔊 Leer Deducciones',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['accent'],
            fg='white',
            activebackground=COLORS['accent_light'],
            relief='flat', bd=0, padx=10, pady=4,
            cursor='hand2',
            command=self._speak_forward_summary
        )
        speak_fwd_btn.pack(side='right')

        paned = tk.PanedWindow(parent, orient='vertical',
                               bg=COLORS['bg_main'], sashwidth=6, relief='flat')
        paned.pack(fill='both', expand=True, padx=14, pady=4)

        # Tabla de disparo de reglas en orden
        steps_frame = tk.Frame(paned, bg=COLORS['bg_panel'])
        paned.add(steps_frame, minsize=260)

        self.forward_tree = ttk.Treeview(
            steps_frame,
            columns=('orden', 'regla', 'formula', 'mecanismo', 'detalle'),
            show='headings',
            style='Tableau.Treeview'
        )
        self.forward_tree.heading('orden',     text='Orden')
        self.forward_tree.heading('regla',     text='Regla')
        self.forward_tree.heading('formula',   text='Fórmula')
        self.forward_tree.heading('mecanismo', text='Mecanismo')
        self.forward_tree.heading('detalle',   text='Disparo y Deducción (Encadenamiento)')

        self.forward_tree.column('orden',     width=55,  anchor='center')
        self.forward_tree.column('regla',     width=65,  anchor='center')
        self.forward_tree.column('formula',   width=120, anchor='center')
        self.forward_tree.column('mecanismo', width=165, anchor='w')
        self.forward_tree.column('detalle',   width=580, anchor='w')

        sb = ttk.Scrollbar(steps_frame, command=self.forward_tree.yview)
        self.forward_tree.configure(yscrollcommand=sb.set)
        self.forward_tree.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self.forward_tree.tag_configure('initial', background='#1E293B', foreground='#93C5FD')
        self.forward_tree.tag_configure('fired',   background='#172530', foreground='#A7F3D0')
        self.forward_tree.tag_configure('contra',  background='#3F1D24', foreground='#FCA5A5')

        # Panel inferior de hechos concluidos
        concl_frame = tk.Frame(paned, bg=COLORS['bg_panel'])
        paned.add(concl_frame, minsize=170)

        self._section_label(concl_frame, 'Hechos Concluidos (Base de Hechos Final)', small=True)
        self.forward_summary_text = tk.Text(
            concl_frame,
            font=self.font_code,
            bg=COLORS['bg_input'],
            fg=COLORS['text_main'],
            relief='flat', bd=6, padx=12, pady=10,
            wrap='word', state='disabled'
        )
        sb_c = ttk.Scrollbar(concl_frame, command=self.forward_summary_text.yview)
        self.forward_summary_text.configure(yscrollcommand=sb_c.set)
        self.forward_summary_text.pack(side='left', fill='both', expand=True, padx=(0, 2), pady=4)
        sb_c.pack(side='right', fill='y', pady=4)

        self.forward_summary_text.tag_configure('ok', foreground=COLORS['success'], font=('Consolas', 11, 'bold'))
        self.forward_summary_text.tag_configure('warn', foreground=COLORS['danger'], font=('Consolas', 11, 'bold'))
        self.forward_summary_text.tag_configure('dim', foreground=COLORS['text_dim'])

    # ── Pestaña: Encadenamiento hacia Atrás (Metas) ──────────────────────────

    def _build_backward_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Encadenamiento hacia Atrás (Demostración por Metas)')

        # Barra de entrada de META
        goal_bar = tk.Frame(parent, bg=COLORS['bg_panel'])
        goal_bar.pack(fill='x', padx=14, pady=(6, 4))

        tk.Label(
            goal_bar,
            text='🎯 Meta:',
            font=self.font_header, bg=COLORS['bg_panel'], fg=COLORS['warning']
        ).pack(side='left', padx=(0, 8))

        self.goal_var = tk.StringVar(value=self.last_goal)
        self.goal_entry = tk.Entry(
            goal_bar,
            textvariable=self.goal_var,
            font=self.font_code,
            bg=COLORS['bg_input'],
            fg=COLORS['text_main'],
            insertbackground=COLORS['accent_light'],
            relief='flat', bd=6
        )
        self.goal_entry.pack(side='left', fill='x', expand=True, padx=(0, 8))
        self.goal_entry.bind('<Return>', lambda e: self._on_prove_goal())
        self.goal_entry.bind('<KeyRelease>', lambda e: self._save_storage())

        prove_btn = tk.Button(
            goal_bar,
            text='🔍 Demostrar Meta',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['btn_bg'],
            fg='white',
            activebackground=COLORS['btn_hover'],
            relief='flat', bd=0, padx=12, pady=6,
            cursor='hand2',
            command=self._on_prove_goal
        )
        prove_btn.pack(side='left', padx=(0, 6))

        mic_goal_btn = tk.Button(
            goal_bar,
            text='🎤 Preguntar',
            font=('Segoe UI', 9, 'bold'),
            bg='#1D4ED8',
            fg='white',
            activebackground='#2563EB',
            relief='flat', bd=0, padx=10, pady=6,
            cursor='hand2',
            command=self._on_voice_ask_goal
        )
        mic_goal_btn.pack(side='left', padx=(0, 6))

        speak_bwd_btn = tk.Button(
            goal_bar,
            text='🔊 Leer',
            font=('Segoe UI', 9, 'bold'),
            bg='#0F766E',
            fg='white',
            activebackground='#0D9488',
            relief='flat', bd=0, padx=10, pady=6,
            cursor='hand2',
            command=self._speak_backward_summary
        )
        speak_bwd_btn.pack(side='left')

        # Barra de sugerencias rápidas de metas (se actualiza al analizar)
        self.goal_chips_frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        self.goal_chips_frame.pack(fill='x', padx=14, pady=(2, 6))
        tk.Label(
            self.goal_chips_frame,
            text='Metas rápidas: (analiza la base de conocimiento para ver los átomos)',
            font=('Segoe UI', 9), bg=COLORS['bg_panel'], fg=COLORS['text_dim']
        ).pack(side='left')

        paned = tk.PanedWindow(parent, orient='vertical',
                               bg=COLORS['bg_main'], sashwidth=6, relief='flat')
        paned.pack(fill='both', expand=True, padx=14, pady=4)

        # Árbol de metas / submetas
        tree_frame = tk.Frame(paned, bg=COLORS['bg_panel'])
        paned.add(tree_frame, minsize=220)

        self.backward_tree = ttk.Treeview(
            tree_frame,
            columns=('estado', 'regla', 'mecanismo', 'detalle'),
            show='tree headings',
            style='Tableau.Treeview'
        )
        self.backward_tree.heading('#0',        text='Meta / Submeta')
        self.backward_tree.heading('estado',    text='Estado')
        self.backward_tree.heading('regla',     text='Regla')
        self.backward_tree.heading('mecanismo', text='Mecanismo')
        self.backward_tree.heading('detalle',   text='Justificación')

        self.backward_tree.column('#0',        width=260, anchor='w')
        self.backward_tree.column('estado',    width=110, anchor='center')
        self.backward_tree.column('regla',     width=110, anchor='center')
        self.backward_tree.column('mecanismo', width=155, anchor='w')
        self.backward_tree.column('detalle',   width=390, anchor='w')

        sb_b = ttk.Scrollbar(tree_frame, command=self.backward_tree.yview)
        self.backward_tree.configure(yscrollcommand=sb_b.set)
        self.backward_tree.pack(side='left', fill='both', expand=True)
        sb_b.pack(side='right', fill='y')

        self.backward_tree.tag_configure('proved', foreground=COLORS['success'])
        self.backward_tree.tag_configure('failed', foreground=COLORS['danger'])

        # Panel de conclusión textual
        res_frame = tk.Frame(paned, bg=COLORS['bg_panel'])
        paned.add(res_frame, minsize=170)

        self._section_label(res_frame, 'Veredicto y Cadena de Demostración', small=True)
        self.backward_result_text = tk.Text(
            res_frame,
            font=self.font_code,
            bg=COLORS['bg_input'],
            fg=COLORS['text_main'],
            relief='flat', bd=6, padx=12, pady=10,
            wrap='word', state='disabled'
        )
        sb_br = ttk.Scrollbar(res_frame, command=self.backward_result_text.yview)
        self.backward_result_text.configure(yscrollcommand=sb_br.set)
        self.backward_result_text.pack(side='left', fill='both', expand=True, pady=4)
        sb_br.pack(side='right', fill='y', pady=4)

        self.backward_result_text.tag_configure('ok', foreground=COLORS['success'], font=('Segoe UI', 12, 'bold'))
        self.backward_result_text.tag_configure('bad', foreground=COLORS['danger'], font=('Segoe UI', 12, 'bold'))
        self.backward_result_text.tag_configure('warn', foreground=COLORS['warning'], font=('Segoe UI', 12, 'bold'))
        self.backward_result_text.tag_configure('chain', foreground=COLORS['text_code'], font=('Consolas', 10))

    # ── Pestañas Existentes ───────────────────────────────────────────────────

    def _build_atoms_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Tabla de Proposiciones Atómicas')
        tk.Label(
            parent,
            text='Mapeo unívoco entre las proposiciones simples en lenguaje natural y sus letras proposicionales.',
            font=self.font_body, bg=COLORS['bg_panel'],
            fg=COLORS['text_dim'], padx=14, pady=4
        ).pack(anchor='w')

        frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        frame.pack(fill='both', expand=True, padx=14, pady=8)

        self.atoms_tree = ttk.Treeview(
            frame,
            columns=('letra', 'proposicion'),
            show='headings',
            style='Tableau.Treeview'
        )
        self.atoms_tree.heading('letra',       text='Letra')
        self.atoms_tree.heading('proposicion', text='Proposición Simple (Significado en Lenguaje Natural)')
        self.atoms_tree.column('letra',       width=80,  anchor='center')
        self.atoms_tree.column('proposicion', width=650, anchor='w')

        sb = ttk.Scrollbar(frame, command=self.atoms_tree.yview)
        self.atoms_tree.configure(yscrollcommand=sb.set)
        self.atoms_tree.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self.atoms_tree.tag_configure('odd',  background='#1E2030')
        self.atoms_tree.tag_configure('even', background=COLORS['bg_tree'])

    def _build_formulas_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Fórmulas Bien Formadas (WFF) y Clasificación de Conectores')
        tk.Label(
            parent,
            text='Cada regla procesada muestra su fórmula lógica y el conector lógico principal que la gobierna.',
            font=self.font_body, bg=COLORS['bg_panel'],
            fg=COLORS['text_dim'], padx=14, pady=4
        ).pack(anchor='w')

        frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        frame.pack(fill='both', expand=True, padx=14, pady=8)

        self.formulas_tree = ttk.Treeview(
            frame,
            columns=('id', 'formula', 'conector', 'texto'),
            show='headings',
            style='Tableau.Treeview'
        )
        self.formulas_tree.heading('id',       text='Regla')
        self.formulas_tree.heading('formula',  text='Fórmula Lógica')
        self.formulas_tree.heading('conector', text='Tipo de Conector Principal')
        self.formulas_tree.heading('texto',    text='Texto en Lenguaje Natural')

        self.formulas_tree.column('id',       width=60,  anchor='center')
        self.formulas_tree.column('formula',  width=200, anchor='w')
        self.formulas_tree.column('conector', width=240, anchor='w')
        self.formulas_tree.column('texto',    width=450, anchor='w')

        sb = ttk.Scrollbar(frame, command=self.formulas_tree.yview)
        self.formulas_tree.configure(yscrollcommand=sb.set)
        self.formulas_tree.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self.formulas_tree.tag_configure('odd',  background='#1E2030')
        self.formulas_tree.tag_configure('even', background=COLORS['bg_tree'])

    def _build_tree_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Diagrama Semántico del Árbol de Tableaux')

        legend_frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        legend_frame.pack(fill='x', padx=14, pady=4)

        legends = [
            ('■ Raíz', COLORS['accent'], 'Premisas Iniciales'),
            ('■ Bloque', COLORS['node_bg'], 'Fórmulas de la Rama'),
            ('✕ CERRADA', COLORS['danger'], 'Contradicción encontrada (Rama Refutada)'),
            ('◉ ABIERTA', COLORS['success'], 'Rama Consistente (Modelo Satisfacible)'),
        ]
        for sym, col, desc in legends:
            f = tk.Frame(legend_frame, bg=COLORS['bg_panel'])
            f.pack(side='left', padx=10)
            tk.Label(f, text=sym, font=('Segoe UI', 9, 'bold'), bg=COLORS['bg_panel'],
                     fg=col).pack(side='left')
            tk.Label(f, text=f': {desc}', font=self.font_body,
                     bg=COLORS['bg_panel'], fg=COLORS['text_dim']).pack(side='left')

        paned = tk.PanedWindow(parent, orient='vertical',
                               bg=COLORS['bg_main'], sashwidth=6,
                               sashrelief='flat')
        paned.pack(fill='both', expand=True, padx=14, pady=6)

        canvas_frame = tk.Frame(paned, bg=COLORS['bg_tree'])
        paned.add(canvas_frame, minsize=320)

        self.tree_canvas = tk.Canvas(
            canvas_frame,
            bg=COLORS['bg_tree'],
            highlightthickness=0,
            bd=0
        )
        hscroll = ttk.Scrollbar(canvas_frame, orient='horizontal',
                                 command=self.tree_canvas.xview)
        vscroll = ttk.Scrollbar(canvas_frame, orient='vertical',
                                 command=self.tree_canvas.yview)
        self.tree_canvas.configure(
            xscrollcommand=hscroll.set,
            yscrollcommand=vscroll.set
        )
        hscroll.pack(side='bottom', fill='x')
        vscroll.pack(side='right',  fill='y')
        self.tree_canvas.pack(side='left', fill='both', expand=True)

        branches_frame = tk.Frame(paned, bg=COLORS['bg_panel'])
        paned.add(branches_frame, minsize=140)

        self._section_label(branches_frame, 'Estado Terminal de Ramas (Hojas)', small=True)

        self.branches_tree = ttk.Treeview(
            branches_frame,
            columns=('rama', 'estado', 'formulas', 'modelo'),
            show='headings',
            style='Tableau.Treeview'
        )
        self.branches_tree.heading('rama',     text='Rama')
        self.branches_tree.heading('estado',   text='Estado')
        self.branches_tree.heading('formulas', text='Fórmulas acumuladas en la Rama')
        self.branches_tree.heading('modelo',   text='Asignación de Verdad / Causa de Cierre')
        self.branches_tree.column('rama',     width=70,  anchor='center')
        self.branches_tree.column('estado',   width=130, anchor='center')
        self.branches_tree.column('formulas', width=520, anchor='w')
        self.branches_tree.column('modelo',   width=320, anchor='w')

        sb2 = ttk.Scrollbar(branches_frame, command=self.branches_tree.yview)
        self.branches_tree.configure(yscrollcommand=sb2.set)
        self.branches_tree.pack(side='left', fill='both', expand=True, padx=6, pady=4)
        sb2.pack(side='right', fill='y', pady=4)

        self.branches_tree.tag_configure('open',   foreground=COLORS['success'])
        self.branches_tree.tag_configure('closed', foreground=COLORS['danger'])

    def _build_steps_tab(self, parent: tk.Frame):
        self._section_label(parent, 'Bitácora Explicativa de Expansión del Tableau')
        tk.Label(
            parent,
            text='Cada paso describe en detalle la regla lógica aplicada (Alfa o Beta), la fórmula de origen y la justificación formal.',
            font=self.font_body, bg=COLORS['bg_panel'],
            fg=COLORS['text_dim'], padx=14, pady=4
        ).pack(anchor='w')

        frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        frame.pack(fill='both', expand=True, padx=14, pady=8)

        self.steps_tree = ttk.Treeview(
            frame,
            columns=('paso', 'tipo', 'regla', 'formula', 'rama', 'explicacion'),
            show='headings',
            style='Tableau.Treeview'
        )
        self.steps_tree.heading('paso',        text='#')
        self.steps_tree.heading('tipo',        text='Clasificación')
        self.steps_tree.heading('regla',       text='Regla Lógica')
        self.steps_tree.heading('formula',     text='Fórmula Evaluada')
        self.steps_tree.heading('rama',        text='Rama')
        self.steps_tree.heading('explicacion', text='Explicación y Justificación Lógica')

        self.steps_tree.column('paso',        width=40,  anchor='center')
        self.steps_tree.column('tipo',        width=120, anchor='center')
        self.steps_tree.column('regla',       width=230, anchor='w')
        self.steps_tree.column('formula',     width=130, anchor='center')
        self.steps_tree.column('rama',        width=60,  anchor='center')
        self.steps_tree.column('explicacion', width=580, anchor='w')

        sb = ttk.Scrollbar(frame, command=self.steps_tree.yview)
        self.steps_tree.configure(yscrollcommand=sb.set)
        self.steps_tree.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self.steps_tree.tag_configure('alpha',  background='#1E2640')
        self.steps_tree.tag_configure('beta',   background='#261E38')

    def _build_result_tab(self, parent: tk.Frame):
        hdr = tk.Frame(parent, bg=COLORS['bg_panel'])
        hdr.pack(fill='x')
        self._section_label(hdr, 'Resultado del Análisis Lógico')

        btn_bar = tk.Frame(parent, bg=COLORS['bg_panel'])
        btn_bar.pack(fill='x', padx=14, pady=(2, 4))
        tk.Button(
            btn_bar,
            text='🔊 Leer Resultado en Voz',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['accent'], fg='white',
            activebackground=COLORS['accent_light'],
            relief='flat', bd=0, padx=10, pady=4,
            cursor='hand2',
            command=self._speak_tableau_result
        ).pack(side='right')

        result_frame = tk.Frame(parent, bg=COLORS['bg_panel'])
        result_frame.pack(fill='both', expand=True, padx=14, pady=8)

        self.result_text = tk.Text(
            result_frame,
            font=self.font_result,
            bg=COLORS['bg_input'],
            fg=COLORS['text_main'],
            relief='flat',
            bd=8,
            padx=16, pady=16,
            wrap='word',
            state='disabled',
            cursor='arrow'
        )
        sb = ttk.Scrollbar(result_frame, command=self.result_text.yview)
        self.result_text.configure(yscrollcommand=sb.set)
        self.result_text.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')

        self.result_text.tag_configure('title',
            font=('Segoe UI', 14, 'bold'), foreground=COLORS['accent_light'],
            spacing1=10, spacing3=6
        )
        self.result_text.tag_configure('section',
            font=('Consolas', 11, 'bold'), foreground=COLORS['warning'],
            spacing1=8, spacing3=2
        )
        self.result_text.tag_configure('model',
            font=('Consolas', 13), foreground=COLORS['text_code'],
            lmargin1=30, lmargin2=30
        )
        self.result_text.tag_configure('unsat',
            font=('Segoe UI', 13, 'bold'), foreground=COLORS['danger'],
            spacing1=10
        )
        self.result_text.tag_configure('success_tag',
            font=('Segoe UI', 12, 'bold'), foreground=COLORS['success'],
            spacing1=6
        )
        self.result_text.tag_configure('dim',
            font=('Segoe UI', 10), foreground=COLORS['text_dim'],
            lmargin1=20
        )

    def _section_label(self, parent, text: str, small: bool = False):
        f = tk.Frame(parent, bg=COLORS['bg_panel'])
        f.pack(fill='x', padx=10, pady=(10, 2))

        lbl_font = self.font_body if small else self.font_header
        tk.Label(
            f, text=text,
            font=lbl_font,
            bg=COLORS['bg_panel'],
            fg=COLORS['accent_light'],
            padx=4
        ).pack(side='left')

        sep = tk.Frame(f, bg=COLORS['accent'], height=2)
        sep.pack(side='left', fill='x', expand=True, padx=6, pady=4)

    # ── Acciones de Voz ──────────────────────────────────────────────────────

    def _on_dictate_kb(self):
        """Dicta una regla o hecho por micrófono y lo agrega al editor."""
        def on_text(recognized: str):
            sentence = recognized.strip()
            if not sentence:
                return
            sentence = sentence[0].upper() + sentence[1:]
            current = self.input_text.get('1.0', 'end').strip()
            new_content = f'{current}\n{sentence}' if current else sentence
            self.input_text.delete('1.0', 'end')
            self.input_text.insert('1.0', new_content)
            self._save_storage()
            if self.auto_voice_var.get():
                self.voice.speak(f'Agregado a la base de conocimiento: {sentence}')

        def on_err(msg: str):
            messagebox.showwarning('Reconocimiento de Voz', msg)

        self.voice.listen_async(on_text, on_err)

    def _on_voice_ask_goal(self):
        """Dicta una pregunta/meta por micrófono, la demuestra y responde en voz."""
        def on_text(recognized: str):
            question = recognized.strip()
            if not question:
                return
            if not question.endswith('?'):
                question = f'¿{question}?'
            self.goal_var.set(question)
            self._save_storage()
            self.notebook.select(2)  # Pestaña Encadenamiento Atrás
            self._on_prove_goal(force_speak=True)

        def on_err(msg: str):
            messagebox.showwarning('Reconocimiento de Voz', msg)

        self.voice.listen_async(on_text, on_err)

    def _speak_forward_summary(self):
        if self.current_forward is None:
            self.voice.speak('Primero analiza la base de conocimiento.')
            return
        fwd = self.current_forward
        if fwd.contradiction:
            self.voice.speak(f'Se detectó una contradicción en el encadenamiento hacia adelante. {fwd.contradiction}')
            return
        deduced = [s for s in fwd.steps if not s['is_initial']]
        if not deduced:
            self.voice.speak('No se dispararon reglas adicionales a los hechos iniciales.')
            return
        parts = [s['detail'] for s in deduced]
        self.voice.speak('Encadenamiento hacia adelante completado. ' + '. '.join(parts))

    def _speak_backward_summary(self):
        if self.current_backward_result is None:
            self.voice.speak('Primero ejecuta una consulta de meta en encadenamiento hacia atrás.')
            return
        self.voice.speak(self.current_backward_result.get('spoken_text', ''))

    def _speak_tableau_result(self):
        if self.current_engine is None or self.current_parser is None:
            self.voice.speak('Primero analiza la base de conocimiento.')
            return
        if self.current_engine.is_unsatisfiable():
            self.voice.speak('La base de conocimiento es insatisfacible porque todas las ramas se cerraron por contradicción.')
        else:
            models = self.current_engine.models()
            if models:
                m = models[0]
                descs = []
                for k, v in sorted(m.items()):
                    d = self.current_parser.atom_descriptions.get(k, k)
                    descs.append(f'{d} es {"verdadero" if v else "falso"}')
                self.voice.speak(
                    f'La base es satisfacible con {len(models)} modelo. En el primer modelo: ' + ', '.join(descs)
                )

    # ── Acciones de Análisis ─────────────────────────────────────────────────

    def _on_clear(self):
        self.input_text.delete('1.0', 'end')
        self._save_storage()

    def _ensure_parsed_kb(self) -> bool:
        """Asegura que exista un análisis actualizado del texto actual."""
        raw = self.input_text.get('1.0', 'end').strip()
        if not raw:
            return False
        if self.current_parser is None or self.current_engine is None:
            self._on_analyze(silent=True)
        return self.current_parser is not None

    def _on_analyze(self, silent: bool = False):
        raw = self.input_text.get('1.0', 'end').strip()
        if not raw:
            if not silent:
                messagebox.showwarning(
                    'Entrada vacía',
                    'Por favor, escribe al menos una regla en la Base de Conocimiento.'
                )
            return

        self._save_storage()

        try:
            parser = NLPParser()
            parsed = parser.parse_knowledge_base(raw)

            if not parsed:
                if not silent:
                    messagebox.showerror(
                        'Sin fórmulas',
                        'No se pudieron extraer fórmulas del texto proporcionado.\n'
                        'Verifica la sintaxis de las oraciones.'
                    )
                return

            formulas = [f for _, f in parsed]

            # 1. Motor de Tableaux
            engine = TableauxEngine()
            engine.initialize(formulas)
            engine.run()

            # 2. Motor de Encadenamiento hacia Adelante
            fwd = ForwardChainingEngine(parsed, parser.atom_descriptions)
            fwd.run()

            self.current_parser = parser
            self.current_parsed = parsed
            self.current_engine = engine
            self.current_forward = fwd

            # Actualizar todas las pestañas
            self._update_atoms_tab(parser)
            self._update_formulas_tab(parsed)
            self._update_tree_tab(engine)
            self._update_steps_tab(engine)
            self._update_result_tab(engine, parser)
            self._update_forward_tab(fwd)
            self._refresh_goal_chips(parser)

            if self.goal_var.get().strip():
                self._on_prove_goal(silent=True)

            if not silent:
                self.notebook.select(0)
                if self.auto_voice_var.get():
                    if engine.is_unsatisfiable():
                        self.voice.speak('Análisis completado. Se detectó una contradicción; la base es insatisfacible.')
                    else:
                        n_fired = sum(1 for s in fwd.steps if not s['is_initial'])
                        self.voice.speak(
                            f'Análisis completado. El árbol tiene {len(engine.open_branches())} rama abierta '
                            f'y en encadenamiento hacia adelante se dispararon {n_fired} reglas.'
                        )

        except Exception as e:
            if not silent:
                messagebox.showerror(
                    'Error en el análisis',
                    f'Ocurrió un error inesperado:\n{str(e)}\n\n'
                    'Revisa la sintaxis de las oraciones.'
                )
            raise

    # ── Actualización de Encadenamiento Adelante y Atrás ─────────────────────

    def _update_forward_tab(self, fwd: ForwardChainingEngine):
        for item in self.forward_tree.get_children():
            self.forward_tree.delete(item)

        for step in fwd.steps:
            if step['is_contradiction']:
                tag = 'contra'
            elif step['is_initial']:
                tag = 'initial'
            else:
                tag = 'fired'

            self.forward_tree.insert(
                '', 'end',
                values=(
                    step['order'],
                    step['rule_id'],
                    step['rule_formula'],
                    step['mechanism'],
                    step['detail']
                ),
                tags=(tag,)
            )

        txt = self.forward_summary_text
        txt.configure(state='normal')
        txt.delete('1.0', 'end')

        if fwd.contradiction:
            txt.insert('end', f'✕ CONTRADICCIÓN DETECTADA:\n  {fwd.contradiction}\n\n', 'warn')
        else:
            txt.insert('end', '◉ ENCADENAMIENTO HACIA ADELANTE COMPLETADO\n\n', 'ok')

        if not fwd.facts:
            txt.insert('end', '  No se encontraron hechos iniciales ni conclusiones deterministas.\n', 'dim')
        else:
            txt.insert('end', '  Hechos conocidos y deducidos:\n', 'dim')
            for atom, val in sorted(fwd.facts.items()):
                v_txt = 'V (Verdadero)' if val else 'F (Falso)'
                desc = fwd.atom_descriptions.get(atom, '')
                src = fwd.fact_sources.get(atom, '')
                is_init = atom in fwd.initial_facts
                origen = f'Hecho inicial ({src})' if is_init else f'Deducido por {src}'
                txt.insert('end', f'    • {atom} = {v_txt:<15} [{desc}]  ← {origen}\n', 'ok' if not fwd.contradiction else 'dim')

        txt.configure(state='disabled')

    def _refresh_goal_chips(self, parser: NLPParser):
        for w in self.goal_chips_frame.winfo_children():
            w.destroy()

        tk.Label(
            self.goal_chips_frame,
            text='Metas rápidas:',
            font=('Segoe UI', 9, 'bold'),
            bg=COLORS['bg_panel'], fg=COLORS['text_dim']
        ).pack(side='left', padx=(0, 6))

        for letter, desc in sorted(parser.atom_descriptions.items()):
            chip = tk.Button(
                self.goal_chips_frame,
                text=f'¿{desc}?',
                font=('Segoe UI', 8, 'bold'),
                bg=COLORS['bg_input'], fg=COLORS['text_code'],
                activebackground=COLORS['accent'], activeforeground='white',
                relief='flat', bd=0, padx=8, pady=2,
                cursor='hand2',
                command=lambda d=desc: self._select_quick_goal(f'¿{d}?')
            )
            chip.pack(side='left', padx=3)

    def _select_quick_goal(self, text: str):
        self.goal_var.set(text)
        self._save_storage()
        self._on_prove_goal()

    def _on_prove_goal(self, silent: bool = False, force_speak: bool = False):
        if not self._ensure_parsed_kb():
            if not silent:
                messagebox.showwarning('Base vacía', 'Escribe primero una Base de Conocimiento para analizar.')
            return

        goal_text = self.goal_var.get().strip()
        if not goal_text:
            if not silent:
                messagebox.showwarning('Meta vacía', 'Escribe o dicta una meta (ejemplo: "¿voy a trabajar?").')
            return

        self._save_storage()

        # Siempre re-analizar si el texto en el editor cambió respecto al último parseo
        raw_now = self.input_text.get('1.0', 'end').strip()
        if raw_now and not silent:
            # Asegurar sincronía con cambios recientes en el editor
            parser_check = NLPParser()
            parsed_check = parser_check.parse_knowledge_base(raw_now)
            if [str(f) for _, f in parsed_check] != [str(f) for _, f in self.current_parsed]:
                self._on_analyze(silent=True)

        goal_formula, err = self.current_parser.parse_goal(goal_text)
        for item in self.backward_tree.get_children():
            self.backward_tree.delete(item)

        txt = self.backward_result_text
        txt.configure(state='normal')
        txt.delete('1.0', 'end')

        if err or goal_formula is None:
            txt.insert('end', f'⚠️  {err}\n', 'warn')
            txt.configure(state='disabled')
            self.current_backward_result = {'spoken_text': err}
            if (force_speak or (not silent and self.auto_voice_var.get())):
                self.voice.speak(err)
            return

        bwd = BackwardChainingEngine(self.current_parsed, self.current_parser.atom_descriptions)
        res = bwd.evaluate_goal(goal_formula)
        status = res['status']
        proof: ProofNode = res['proof']

        # Poblar Treeview jerárquico de submetas
        display_root = res['opposite_proof'] if status == 'REFUTADA' else proof
        self._insert_proof_tree('', display_root)

        chain_lines = self._format_proof_chain(display_root)

        if status == 'DEMOSTRADA':
            txt.insert('end', f'✅  META DEMOSTRADA: "{goal_text}" ES VERDADERO ({proof.goal_str})\n\n', 'ok')
            txt.insert('end', 'Cadena de reglas y submetas que la justifican:\n', 'chain')
            for line in chain_lines:
                txt.insert('end', f'{line}\n', 'chain')
            spoken = f'Sí, la meta {proof.goal_desc} queda demostrada como verdadera.'
            if proof.rule_id:
                spoken += f' Se justifica mediante la regla {proof.rule_id}.'
        elif status == 'REFUTADA':
            opp = res['opposite_proof']
            txt.insert('end', f'❌  META REFUTADA: "{goal_text}" ES FALSA (se demuestra {opp.goal_str})\n\n', 'bad')
            txt.insert('end', 'Cadena que demuestra la negación de la meta:\n', 'chain')
            for line in chain_lines:
                txt.insert('end', f'{line}\n', 'chain')
            spoken = f'No, la meta {proof.goal_desc} es falsa; se demostró lo contrario, es decir {opp.goal_desc}.'
        else:
            txt.insert('end', f'⚠️  NO DEMOSTRABLE: No hay evidencia suficiente para "{goal_text}" ({proof.goal_str})\n\n', 'warn')
            txt.insert('end', 'Búsqueda realizada:\n', 'chain')
            for line in chain_lines:
                txt.insert('end', f'{line}\n', 'chain')
            spoken = f'No se puede demostrar ni refutar {proof.goal_desc} con las reglas actuales.'

        txt.configure(state='disabled')
        self.current_backward_result = {'result': res, 'spoken_text': spoken}

        if force_speak or (not silent and self.auto_voice_var.get()):
            self.voice.speak(spoken)

    def _insert_proof_tree(self, parent_iid: str, node: ProofNode):
        estado = '✔ DEMOSTRADA' if node.proved else '✘ NO PROBADA'
        regla = f'{node.rule_id} ({node.rule_formula})' if node.rule_id else '—'
        tag = 'proved' if node.proved else 'failed'
        label = f'{node.goal_str} [{node.goal_desc}]'

        iid = self.backward_tree.insert(
            parent_iid, 'end',
            text=label,
            values=(estado, regla, node.mechanism, node.detail),
            tags=(tag,),
            open=True
        )
        for ch in node.children:
            self._insert_proof_tree(iid, ch)

    def _format_proof_chain(self, node: ProofNode, indent: int = 0) -> List[str]:
        pad = '  ' * indent
        prefix = '└─ ' if indent > 0 else '🎯 '
        icon = '✔' if node.proved else '✘'
        rule_txt = f' [Regla {node.rule_id}: {node.rule_formula} · {node.mechanism}]' if node.rule_id else f' [{node.mechanism}]'
        lines = [f'{pad}{prefix}{icon} {node.goal_str} ({node.goal_desc}){rule_txt}']
        for ch in node.children:
            lines.extend(self._format_proof_chain(ch, indent + 1))
        return lines

    # ── Actualización de Pestañas Existentes ─────────────────────────────────

    def _update_atoms_tab(self, parser: NLPParser):
        for item in self.atoms_tree.get_children():
            self.atoms_tree.delete(item)

        for i, (letter, description) in enumerate(
            sorted(parser.atom_descriptions.items())
        ):
            tag = 'odd' if i % 2 else 'even'
            self.atoms_tree.insert(
                '', 'end',
                values=(letter, description),
                tags=(tag,)
            )

    def _update_formulas_tab(self, parsed: List[Tuple[str, Formula]]):
        for item in self.formulas_tree.get_children():
            self.formulas_tree.delete(item)

        for i, (text, formula) in enumerate(parsed):
            tag = 'odd' if i % 2 else 'even'
            conector_desc = formula.connector_description()
            self.formulas_tree.insert(
                '', 'end',
                values=(f'R{i+1}', str(formula), conector_desc, text),
                tags=(tag,)
            )

    def _update_steps_tab(self, engine: TableauxEngine):
        for item in self.steps_tree.get_children():
            self.steps_tree.delete(item)

        for i, step in enumerate(engine.steps):
            is_beta = step.get('splits', False)
            tag = 'beta' if is_beta else 'alpha'
            self.steps_tree.insert(
                '', 'end',
                values=(
                    i + 1,
                    step['rule'],
                    step['rule_name'],
                    step['from'],
                    f"B{step['branch']}",
                    step['explanation']
                ),
                tags=(tag,)
            )

    def _update_tree_tab(self, engine: TableauxEngine):
        for item in self.branches_tree.get_children():
            self.branches_tree.delete(item)

        all_atoms = engine.all_atoms

        for branch in engine.branches:
            formulas_str = '  ·  '.join(str(n.formula) for n in branch.nodes)
            if branch.closed:
                estado = '✕  CERRADA'
                modelo = f'Contradicción: {branch.close_reason}'
                tag = 'closed'
            else:
                estado = '◉  ABIERTA'
                m = branch.model(all_atoms)
                modelo = '  '.join(f'{k}={("V" if v else "F")}' for k, v in sorted(m.items()))
                tag = 'open'

            self.branches_tree.insert(
                '', 'end',
                values=(f'B{branch.id}', estado, formulas_str, modelo),
                tags=(tag,)
            )

        self._draw_semantic_tree_diagram(engine)

    def _draw_semantic_tree_diagram(self, engine: TableauxEngine):
        canvas = self.tree_canvas
        canvas.delete('all')

        if not engine.root:
            return

        def count_leaves(node: TableauBranch) -> int:
            if not node.children:
                return 1
            return sum(count_leaves(c) for c in node.children)

        def tree_depth(node: TableauBranch) -> int:
            if not node.children:
                return 1
            return 1 + max(tree_depth(c) for c in node.children)

        total_leaves = count_leaves(engine.root)
        depth = tree_depth(engine.root)

        col_width = 240
        level_height = 160
        margin_x = 60
        margin_y = 50

        total_width = max(1100, total_leaves * col_width + margin_x * 2)
        total_height = max(700, depth * level_height + margin_y * 2 + 80)
        canvas.configure(scrollregion=(0, 0, total_width, total_height))

        positions = {}
        leaf_counter = [0]

        def compute_positions(branch: TableauBranch, current_depth: int):
            y = margin_y + current_depth * level_height
            if not branch.children:
                x = margin_x + leaf_counter[0] * col_width + col_width / 2
                leaf_counter[0] += 1
                positions[branch.id] = (x, y)
                return x
            else:
                child_xs = [compute_positions(child, current_depth + 1) for child in branch.children]
                x = sum(child_xs) / len(child_xs)
                positions[branch.id] = (x, y)
                return x

        compute_positions(engine.root, 0)

        def draw_edges(branch: TableauBranch):
            px, py = positions[branch.id]
            for child in branch.children:
                cx, cy = positions[child.id]

                canvas.create_line(
                    px, py + 25, cx, cy - 25,
                    fill=COLORS['accent_light'], width=2, smooth=True
                )

                if child.branch_label:
                    mid_x = (px + cx) / 2
                    mid_y = (py + cy) / 2
                    canvas.create_rectangle(
                        mid_x - 35, mid_y - 10, mid_x + 35, mid_y + 10,
                        fill=COLORS['bg_main'], outline=COLORS['border']
                    )
                    canvas.create_text(
                        mid_x, mid_y,
                        text=child.branch_label,
                        fill=COLORS['warning'],
                        font=('Consolas', 9, 'bold')
                    )

                draw_edges(child)

        draw_edges(engine.root)

        def draw_nodes(branch: TableauBranch):
            x, y = positions[branch.id]

            if branch.parent is None:
                title = f"Raíz (B{branch.id})"
                lines = [str(n.formula) for n in branch.nodes]
                bg_color = COLORS['accent']
                border_color = COLORS['accent_light']
            else:
                title = f"Rama B{branch.id}"
                lines = [str(f) for f in branch.step_added_formulas]
                if not lines:
                    lines = [str(n.formula) for n in branch.nodes[-2:]]
                bg_color = COLORS['node_bg']
                border_color = COLORS['node_border']

            box_w = 170
            box_h = max(52, 28 + len(lines) * 18)

            x1 = x - box_w / 2
            y1 = y - box_h / 2
            x2 = x + box_w / 2
            y2 = y + box_h / 2

            canvas.create_rectangle(
                x1, y1, x2, y2,
                fill=bg_color, outline=border_color, width=2
            )

            canvas.create_text(
                x, y1 + 12,
                text=title,
                fill='white',
                font=('Segoe UI', 9, 'bold')
            )

            curr_y = y1 + 28
            for f_str in lines:
                canvas.create_text(
                    x, curr_y,
                    text=f_str,
                    fill=COLORS['text_code'],
                    font=('Consolas', 9, 'bold')
                )
                curr_y += 18

            if not branch.children:
                badge_y = y2 + 18
                if branch.closed:
                    canvas.create_rectangle(
                        x - 70, badge_y - 12, x + 70, badge_y + 12,
                        fill=COLORS['danger'], outline=''
                    )
                    canvas.create_text(
                        x, badge_y,
                        text=f"✕ CERRADA\n({branch.close_reason})",
                        fill='white',
                        font=('Consolas', 8, 'bold'),
                        justify='center'
                    )
                else:
                    m = branch.model(engine.all_atoms)
                    model_str = ', '.join(f'{k}={"V" if v else "F"}' for k, v in sorted(m.items()))
                    canvas.create_rectangle(
                        x - 75, badge_y - 12, x + 75, badge_y + 12,
                        fill=COLORS['success'], outline=''
                    )
                    canvas.create_text(
                        x, badge_y,
                        text=f"◉ ABIERTA\n{model_str}",
                        fill='white',
                        font=('Consolas', 8, 'bold'),
                        justify='center'
                    )

            for child in branch.children:
                draw_nodes(child)

        draw_nodes(engine.root)

    def _update_result_tab(self, engine: TableauxEngine, parser: NLPParser):
        txt = self.result_text
        txt.configure(state='normal')
        txt.delete('1.0', 'end')

        txt.insert('end', '\n  Resultado del Análisis Lógico por Tableaux Semánticos\n', 'title')
        txt.insert('end', '  ' + '─' * 55 + '\n\n', 'dim')

        total    = len(engine.branches)
        closed   = sum(1 for b in engine.branches if b.closed)
        open_cnt = total - closed

        stats = (
            f'  Total de ramas terminales (hojas):  {total}\n'
            f'  Ramas refutadas / cerradas ✕:       {closed}\n'
            f'  Ramas consistentes / abiertas ◉:    {open_cnt}\n'
        )
        txt.insert('end', stats, 'dim')
        txt.insert('end', '\n')

        if engine.is_unsatisfiable():
            txt.insert('end', '  ✕  BASE DE CONOCIMIENTO CONTRADICTORIA (INSATISFACIBLE)\n', 'unsat')
            txt.insert('end',
                '  Todas las ramas del árbol se cerraron por contradicción lógica (A y ¬A).\n'
                '  Por lo tanto, la Base de Conocimiento es inconsistente y no admite ningún modelo.\n',
                'dim'
            )
        else:
            txt.insert('end', '  ◉  BASE DE CONOCIMIENTO CONSISTENTE (SATISFACIBLE)\n\n', 'success_tag')
            models = engine.models()
            txt.insert('end',
                f'  Se encontraron {len(models)} modelo(s) que satisfacen todas las reglas simultáneamente:\n\n',
                'dim'
            )

            atom_desc = parser.atom_descriptions

            for idx, model in enumerate(models):
                branch = engine.open_branches()[idx]
                txt.insert('end',
                    f'  ── Modelo {idx + 1} (Rama B{branch.id}) ──\n',
                    'section'
                )

                for atom, value in sorted(model.items()):
                    val_str = 'V (Verdadero)' if value else 'F (Falso)'
                    desc    = atom_desc.get(atom, '')
                    line    = f'    {atom} = {val_str:<15}  [{desc}]\n'
                    txt.insert('end', line, 'model')

                txt.insert('end', '\n')

            txt.insert('end', '  ── Resumen de Modelos ──\n', 'section')
            for idx, model in enumerate(models):
                compact = '  '.join(
                    f'{k}={"V" if v else "F"}'
                    for k, v in sorted(model.items())
                )
                txt.insert('end', f'    Modelo {idx+1}:  {compact}\n', 'model')

        txt.configure(state='disabled')


# ─────────────────────────────────────────────────────────────────────────────
#  PUNTO DE ENTRADA
# ─────────────────────────────────────────────────────────────────────────────

def main():
    root = tk.Tk()
    app  = TableauxGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
