import React, { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";
import { supabase } from "./supabaseClient";
import {
  ChevronLeft, ChevronRight, X, Trash2, MessageSquare,
  Users, ChevronDown, ChevronUp, Check, Plus, Pencil, LayoutGrid, Table2, Repeat, CalendarDays, Settings2, Move, Archive, Send, Copy, Image as ImageIcon,
} from "lucide-react";

const LOGO_B64 = "data:image/png;base64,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";

const MANAGERS = ["Pierre Arnaud", "Greg"];
const DAY_NAMES = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"];
const DAY_SHORT = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"];

const RANGE_START = 8 * 60;
const RANGE_END = 23 * 60 + 30;
const RANGE_TOTAL = RANGE_END - RANGE_START;
const RANGE_MAX = 28 * 60; // fin de créneau possible jusqu'à 4h du matin (jour suivant)
const HOURS = Array.from({ length: 16 }, (_, i) => 8 + i);

const PRESETS = [
  { key: "matin", label: "Matin", start: 9 * 60 + 30, end: 16 * 60 + 30 },
  { key: "journee", label: "Journée", start: 11 * 60, end: 18 * 60 },
  { key: "soiree", label: "Soirée", start: 16 * 60 + 30, end: 23 * 60 + 30 },
  { key: "weekend", label: "Weekend", start: 9 * 60 + 30, end: 20 * 60 + 30 },
];

const EXTRA_COLORS = { bg: "bg-pink-500", text: "text-pink-700" };
function ProfileChip({ label, active, manager, onClick }) {
  return (
    <button
      onClick={onClick}
      className={"shrink-0 rounded-full px-3 py-1.5 text-sm font-bold border " + (active ? "bg-amber-400 text-emerald-950 border-amber-300" : manager ? "bg-transparent text-emerald-200 border-emerald-600" : "bg-emerald-800 text-white border-emerald-700")}
    >
      {label}
    </button>
  );
}
function personColor(name, employees) {
  const e = (employees || []).find((x) => x.name === name);
  if (e) return EMP_PALETTE[e.colorIdx % EMP_PALETTE.length].bg;
  if (name === "Tout le monde") return "bg-emerald-700";
  const mi = MANAGERS.indexOf(name);
  if (mi === 0) return "bg-indigo-600";
  if (mi === 1) return "bg-sky-600";
  return "bg-slate-500";
}
function PersonPill({ name, employees, dim, big }) {
  const initial = (name || "?").trim().charAt(0).toUpperCase();
  return (
    <span className={"inline-flex items-center gap-1 rounded-full pl-0.5 py-0.5 font-bold text-white whitespace-nowrap " + (big ? "pr-3 text-sm " : "pr-2 text-xs ") + personColor(name, employees) + (dim ? " opacity-40" : "")}>
      <span className="rounded-full bg-white flex items-center justify-center text-slate-700" style={big ? { width: "22px", height: "22px", fontSize: "12px" } : { width: "16px", height: "16px", fontSize: "10px" }}>{initial}</span>
      {name}
    </span>
  );
}
function PersonCounters({ items, selected, onSelect, total, totalLate, employees }) {
  const badge = (count, late) => (
    <span className={"rounded-full text-white font-bold flex items-center justify-center " + (count === 0 ? "bg-slate-300" : late ? "bg-rose-500" : "bg-emerald-600")} style={{ minWidth: "20px", height: "20px", fontSize: "11px", padding: "0 5px" }}>{count}</span>
  );
  return (
    <div className="flex flex-wrap gap-1.5 mb-4">
      <button onClick={() => onSelect("all")} className={"flex items-center gap-1.5 rounded-full border pl-3 pr-1.5 py-1 text-xs font-bold " + (selected === "all" ? "border-emerald-600 bg-emerald-50 text-emerald-900 ring-2 ring-emerald-200" : "border-slate-200 bg-white text-slate-600")}>
        Tous {badge(total, totalLate)}
      </button>
      {items.map((it) => (
        <button key={it.name} onClick={() => onSelect(selected === it.name ? "all" : it.name)} className={"flex items-center gap-1.5 rounded-full border pl-1 pr-1.5 py-1 text-xs font-bold " + (selected === it.name ? "border-emerald-600 bg-emerald-50 text-emerald-900 ring-2 ring-emerald-200" : "border-slate-200 bg-white text-slate-600") + (it.count === 0 && selected !== it.name ? " opacity-60" : "")}>
          <span className={"rounded-full text-white flex items-center justify-center " + personColor(it.name, employees)} style={{ width: "20px", height: "20px", fontSize: "11px" }}>{it.name.trim().charAt(0).toUpperCase()}</span>
          {it.name} {badge(it.count, it.late)}
        </button>
      ))}
    </div>
  );
}

const EMP_PALETTE = [
  { bg: "bg-orange-500", text: "text-orange-700" },
  { bg: "bg-yellow-500", text: "text-yellow-700" },
  { bg: "bg-red-400", text: "text-red-700" },
  { bg: "bg-blue-600", text: "text-blue-700" },
  { bg: "bg-green-600", text: "text-green-700" },
  { bg: "bg-violet-600", text: "text-violet-700" },
  { bg: "bg-slate-500", text: "text-slate-700" },
  { bg: "bg-teal-600", text: "text-teal-700" },
  { bg: "bg-fuchsia-600", text: "text-fuchsia-700" },
  { bg: "bg-lime-600", text: "text-lime-700" },
];

const EMPLOYEES_SEED = [
  { id: "emp-1", name: "Aurélie", colorIdx: 0 },
  { id: "emp-2", name: "Nathan", colorIdx: 1 },
  { id: "emp-3", name: "Ewan", colorIdx: 2 },
  { id: "emp-4", name: "Tom", colorIdx: 3 },
  { id: "emp-5", name: "Blanche", colorIdx: 4 },
];

const PLANNING_SEED = {
  "2026-11-02": [
    { id: "seedp4-1", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-2", day: 0, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-3", day: 1, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-4", day: 2, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-5", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-6", day: 3, employee: "Ewan", start: 810, end: 1380, comment: "" },
    { id: "seedp4-7", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-8", day: 5, employee: "Ewan", start: 570, end: 1230, comment: "" },
    { id: "seedp4-9", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-11-09": [
    { id: "seedp4-10", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-11", day: 0, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-12", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-13", day: 1, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-14", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-15", day: 2, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-16", day: 2, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-17", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-18", day: 3, employee: "Nathan", start: 810, end: 1380, comment: "" },
    { id: "seedp4-19", day: 3, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-20", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-21", day: 4, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-22", day: 5, employee: "Nathan", start: 570, end: 1230, comment: "" },
    { id: "seedp4-23", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-11-16": [
    { id: "seedp4-24", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-25", day: 0, employee: "Nathan", start: 1020, end: 1380, comment: "" },
    { id: "seedp4-26", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-27", day: 1, employee: "Nathan", start: 1020, end: 1380, comment: "" },
    { id: "seedp4-28", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-29", day: 2, employee: "Tom", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-30", day: 2, employee: "Ewan", start: 570, end: 990, comment: "" },
    { id: "seedp4-31", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-32", day: 3, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-33", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-34", day: 4, employee: "Tom", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-35", day: 4, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-36", day: 5, employee: "Nathan", start: 510, end: 990, comment: "" },
    { id: "seedp4-37", day: 5, employee: "Tom", start: 570, end: 1230, comment: "" },
    { id: "seedp4-38", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-11-23": [
    { id: "seedp4-39", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-40", day: 0, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-41", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-42", day: 1, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-43", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-44", day: 2, employee: "Nathan", start: 570, end: 990, comment: "" },
    { id: "seedp4-45", day: 2, employee: "Tom", start: 690, end: 1110, comment: "" },
    { id: "seedp4-46", day: 2, employee: "Ewan", start: 870, end: 1380, comment: "" },
    { id: "seedp4-47", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-48", day: 3, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-49", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-50", day: 4, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-51", day: 5, employee: "Ewan", start: 510, end: 1230, comment: "" },
    { id: "seedp4-52", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-11-30": [
    { id: "seedp4-53", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-54", day: 0, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-55", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-56", day: 1, employee: "Tom", start: 900, end: 1380, comment: "" },
    { id: "seedp4-57", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-58", day: 2, employee: "Nathan", start: 870, end: 1380, comment: "" },
    { id: "seedp4-59", day: 2, employee: "Ewan", start: 810, end: 1230, comment: "" },
    { id: "seedp4-60", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-61", day: 3, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-62", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-63", day: 4, employee: "Tom", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-64", day: 4, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-65", day: 5, employee: "Nathan", start: 510, end: 1230, comment: "" },
    { id: "seedp4-66", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-12-07": [
    { id: "seedp4-67", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-68", day: 0, employee: "Tom", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-69", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-70", day: 1, employee: "Tom", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-71", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-72", day: 2, employee: "Nathan", start: 570, end: 990, comment: "" },
    { id: "seedp4-73", day: 2, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-74", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-75", day: 3, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-76", day: 3, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-77", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-78", day: 4, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-79", day: 4, employee: "Ewan", start: 570, end: 990, comment: "" },
    { id: "seedp4-80", day: 5, employee: "Tom", start: 510, end: 1230, comment: "" },
    { id: "seedp4-81", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-12-14": [
    { id: "seedp4-82", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-83", day: 0, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-84", day: 0, employee: "Tom", start: 570, end: 990, comment: "" },
    { id: "seedp4-85", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-86", day: 1, employee: "Nathan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-87", day: 1, employee: "Tom", start: 960, end: 1380, comment: "" },
    { id: "seedp4-88", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-89", day: 2, employee: "Nathan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-90", day: 2, employee: "Ewan", start: 810, end: 1380, comment: "" },
    { id: "seedp4-91", day: 3, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-92", day: 4, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-93", day: 4, employee: "Tom", start: 1020, end: 1380, comment: "" },
    { id: "seedp4-94", day: 5, employee: "Ewan", start: 570, end: 1230, comment: "" },
    { id: "seedp4-95", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
  "2026-12-21": [
    { id: "seedp4-96", day: 0, employee: "Aurélie", start: 1020, end: 1380, comment: "" },
    { id: "seedp4-97", day: 0, employee: "Nathan", start: 570, end: 990, comment: "" },
    { id: "seedp4-98", day: 0, employee: "Tom", start: 990, end: 1380, comment: "" },
    { id: "seedp4-99", day: 0, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-100", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-101", day: 1, employee: "Nathan", start: 810, end: 1380, comment: "" },
    { id: "seedp4-102", day: 1, employee: "Tom", start: 780, end: 1230, comment: "" },
    { id: "seedp4-103", day: 1, employee: "Ewan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-104", day: 2, employee: "Aurélie", start: 1080, end: 1380, comment: "" },
    { id: "seedp4-105", day: 2, employee: "Tom", start: 690, end: 1260, comment: "" },
    { id: "seedp4-106", day: 2, employee: "Ewan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-107", day: 3, employee: "Aurélie", start: 570, end: 1110, comment: "" },
    { id: "seedp4-108", day: 5, employee: "Nathan", start: 570, end: 1230, comment: "" },
    { id: "seedp4-109", day: 6, employee: "Tom", start: 570, end: 1230, comment: "" },
  ],
  "2026-12-28": [
    { id: "seedp4-110", day: 0, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-111", day: 0, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-112", day: 0, employee: "Ewan", start: 570, end: 990, comment: "" },
    { id: "seedp4-113", day: 1, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-114", day: 1, employee: "Nathan", start: 990, end: 1380, comment: "" },
    { id: "seedp4-115", day: 1, employee: "Tom", start: 570, end: 990, comment: "" },
    { id: "seedp4-116", day: 1, employee: "Ewan", start: 570, end: 960, comment: "" },
    { id: "seedp4-117", day: 2, employee: "Aurélie", start: 990, end: 1380, comment: "" },
    { id: "seedp4-118", day: 2, employee: "Nathan", start: 690, end: 1110, comment: "" },
    { id: "seedp4-119", day: 2, employee: "Tom", start: 810, end: 1380, comment: "" },
    { id: "seedp4-120", day: 2, employee: "Ewan", start: 570, end: 900, comment: "" },
    { id: "seedp4-121", day: 3, employee: "Ewan", start: 570, end: 1110, comment: "" },
    { id: "seedp4-122", day: 5, employee: "Tom", start: 570, end: 1230, comment: "" },
    { id: "seedp4-123", day: 6, employee: "Blanche", start: 570, end: 1230, comment: "" },
  ],
};

const MARKERS_SEED = [
  { id: "mkseed-1", date: "2026-11-03", employee: "Aurélie", type: "cp" },
  { id: "mkseed-2", date: "2026-11-04", employee: "Aurélie", type: "cp" },
];


const EVENTS_SEED = {};


function empColor(name, employees) {
  const emp = employees.find((e) => e.name === name);
  if (!emp) return { bg: "bg-slate-400", text: "text-slate-600" };
  return EMP_PALETTE[emp.colorIdx % EMP_PALETTE.length];
}



const OUVERTURE_SEED = [
  { id: "o1", group: "Ouverture", text: "Allumer les lumières étagères, frigo, tireuse et salle", freq: "" },
  { id: "o2", group: "Ouverture", text: "Fermer la caisse de la veille (noter dans le fichier caisse)", freq: "" },
  { id: "o3", group: "Ouverture", text: "Multimédia : écran caméras + splitter + ampli + écrans TV (programme sports) + musique", freq: "" },
  { id: "o4", group: "Check", text: "État des sols : passage balai si besoin", freq: "" },
  { id: "o5", group: "Check", text: "État des tables : passage éponge si besoin", freq: "" },
  { id: "o6", group: "Check", text: "Mise en place de la salle (chaises, tabourets, tables)", freq: "" },
  { id: "o7", group: "Check", text: "Remplir les frigos + chips + snacking + saucissons", freq: "" },
  { id: "o8", group: "Sport", text: "Ouverture de la porte partie sport et allumer la musique", freq: "" },
  { id: "o9", group: "Sport", text: "Check état des terrains", freq: "" },
  { id: "o10", group: "Vestiaires & Sanitaire", text: "Check poubelles et affaires oubliées/douches", freq: "" },
  { id: "o11", group: "Vestiaires & Sanitaire", text: "Mettre un coup de sent-bon si besoin", freq: "" },
  { id: "o12", group: "Vestiaires & Sanitaire", text: "Check niveau PQ/essuie-mains/savons/désodorisant", freq: "" },
  { id: "o13", group: "Vestiaires & Sanitaire", text: "Check lave-linge", freq: "" },
];

const FERMETURE_SEED = [
  { id: "f1", group: "Bar & accueil", text: "Débarrasser et nettoyer les tables et le bar", freq: "" },
  { id: "f2", group: "Bar & accueil", text: "Nettoyer les sols (aspirateur et serpillère si besoin)", freq: "" },
  { id: "f3", group: "Bar & accueil", text: "Vaisselles/planches à laver/sécher/ranger", freq: "" },
  { id: "f4", group: "Bar & accueil", text: "Nettoyer la tireuse et la trancheuse", freq: "" },
  { id: "f5", group: "Bar & accueil", text: "Éteindre le lave-verres", freq: "" },
  { id: "f6", group: "Bar & accueil", text: "Check poubelles (remplacer si plus de la moitié)", freq: "" },
  { id: "f7", group: "Bar & accueil", text: "Faire le réassort", freq: "" },
  { id: "f8", group: "Bar & accueil", text: "Éteindre PC, TV, chauffage, lave-verre, fléchettes et lumières", freq: "" },
  { id: "f9", group: "Bar & accueil", text: "Fermer les fenêtres/portes", freq: "" },
  { id: "f10", group: "Salle Hybride", text: "Nettoyer les sols, check poubelle et produit DIY", freq: "" },
  { id: "f11", group: "Salle Hybride", text: "Éteindre chauffage", freq: "" },
  { id: "f12", group: "Cuisine", text: "Ranger et filmer toute la nourriture", freq: "" },
  { id: "f13", group: "Cuisine", text: "Nettoyer table et sol", freq: "" },
  { id: "f14", group: "Cuisine", text: "Prise T° frigo", freq: "", valueLabel: "Température (°C)" },
  { id: "f15", group: "Sport", text: "Check des terrains/check poubelles", freq: "" },
  { id: "f16", group: "Sport", text: "Éteindre ventilation/enceinte et la rentrer", freq: "" },
  { id: "f17", group: "Sport", text: "Fermer toutes les portes", freq: "" },
  { id: "f18", group: "Vestiaires & Sanitaire", text: "Check poubelles et affaires oubliées/douches", freq: "" },
  { id: "f19", group: "Vestiaires & Sanitaire", text: "Nettoyer les sols, WC et lavabo", freq: "" },
  { id: "f20", group: "Vestiaires & Sanitaire", text: "Check niveau PQ/essuie-mains/savons/désodorisant", freq: "" },
  { id: "f21", group: "Vestiaires & Sanitaire", text: "Lancer machine à laver avec chasubles sales", freq: "" },
  { id: "f22", group: "Sécurité & Clôture", text: "Fermer les 3 portes extérieures et mettre l'alarme", freq: "" },
  { id: "f23", group: "Sécurité & Clôture", text: "Vider cendriers et ranger les chaises/tables", freq: "" },
  { id: "f24", group: "Sécurité & Clôture", text: "Vérifier que le parking soit vide", freq: "" },
];

const ANNIV_SLOTS = ["13h30", "15h", "16h30"];
const ANNIV_DURATIONS = ["1h", "1h30"];
const FFT_LEVELS = ["P25", "P50", "P100", "P250", "P500"];
const LOISIRS_TYPES = ["Tournoi padel loisirs", "Tournoi squash", "Tournoi badminton", "Tournoi pickleball", "Tournoi 4 raquettes", "Autres"];

const EVENT_GROUPS_SEED = [
  { id: "eg1", name: "Event" },
  { id: "eg3", name: "Actualité" },
];

const EVENT_ENTRIES_SEED = [
  { id: "evtseed-1", date: "2026-08-31", kind: "simple", category: "Actualité", comment: "Installation FOOT" },
  { id: "evtseed-2", date: "2026-09-01", kind: "simple", category: "Actualité", comment: "Installation FOOT" },
  { id: "evtseed-3", date: "2026-09-02", kind: "simple", category: "Actualité", comment: "Installation FOOT" },
  { id: "evtseed-4", date: "2026-09-03", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-5", date: "2026-09-03", kind: "simple", category: "Actualité", comment: "Installation FOOT" },
  { id: "evtseed-6", date: "2026-09-04", kind: "reservation", forWhom: "10H - 11H30 : Padel Business Club", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-7", date: "2026-09-04", kind: "simple", category: "Actualité", comment: "Installation FOOT" },
  { id: "evtseed-8", date: "2026-09-06", kind: "simple", category: "Event", comment: "Tournoi Padel Découverte Femmes + Cours Yoga : 10h - 12h" },
  { id: "evtseed-9", date: "2026-09-09", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-10", date: "2026-09-10", kind: "reservation", forWhom: "EPIDE 10h - 11h30", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-11", date: "2026-09-11", kind: "simple", category: "Event", comment: "Leizup" },
  { id: "evtseed-12", date: "2026-09-11", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-13", date: "2026-09-12", kind: "simple", category: "Event", comment: "STAND Décathlon" },
  { id: "evtseed-14", date: "2026-09-13", kind: "simple", category: "Event", comment: "Ambulances Jussieu" },
  { id: "evtseed-15", date: "2026-09-15", kind: "reservation", forWhom: "Bar: deci'apero", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-16", date: "2026-09-18", kind: "simple", category: "Event", comment: "COX" },
  { id: "evtseed-17", date: "2026-09-18", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-18", date: "2026-09-19", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-19", date: "2026-09-24", kind: "reservation", forWhom: "Tournoi Infinity - 9h30 - 12h30", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-20", date: "2026-09-24", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-21", date: "2026-09-25", kind: "simple", category: "Event", comment: "Comedy Club" },
  { id: "evtseed-22", date: "2026-09-26", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi padel loisirs", comment: "" },
  { id: "evtseed-23", date: "2026-09-29", kind: "tournoi", subtype: "fft", level: "P25", comment: "" },
  { id: "evtseed-24", date: "2026-10-02", kind: "reservation", forWhom: "10H - 11H30 : Padel Business Club", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-25", date: "2026-10-02", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi squash", comment: "" },
  { id: "evtseed-26", date: "2026-10-03", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-27", date: "2026-10-07", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-28", date: "2026-10-08", kind: "reservation", forWhom: "Bar: deci'dej", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-29", date: "2026-10-08", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-30", date: "2026-10-09", kind: "reservation", forWhom: "Bar et Sport: OPELLA - 100 personnes", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-31", date: "2026-10-10", kind: "tournoi", subtype: "fft", level: "P250", comment: "" },
  { id: "evtseed-32", date: "2026-10-13", kind: "reservation", forWhom: "EPIDE 10h - 11h30", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-33", date: "2026-10-13", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-34", date: "2026-10-15", kind: "reservation", forWhom: "Soirée Projection Mathieu Durieux - 19h", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-35", date: "2026-10-16", kind: "simple", category: "Event", comment: "COX" },
  { id: "evtseed-36", date: "2026-10-17", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-37", date: "2026-10-22", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-38", date: "2026-10-23", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-39", date: "2026-10-29", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-40", date: "2026-10-30", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi pickleball", comment: "" },
  { id: "evtseed-41", date: "2026-10-31", kind: "simple", category: "Event", comment: "Soirée Delvallez ? 70PAX" },
  { id: "evtseed-42", date: "2026-10-31", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-43", date: "2026-11-03", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-44", date: "2026-11-05", kind: "reservation", forWhom: "Bar: deci'apero", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-45", date: "2026-11-05", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-46", date: "2026-11-06", kind: "reservation", forWhom: "10H - 11H30 : Padel Business Club", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-47", date: "2026-11-12", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-48", date: "2026-11-13", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi badminton", comment: "" },
  { id: "evtseed-49", date: "2026-11-14", kind: "tournoi", subtype: "fft", level: "P250", comment: "" },
  { id: "evtseed-50", date: "2026-11-17", kind: "reservation", forWhom: "EPIDE 10h - 11h30", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-51", date: "2026-11-19", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-52", date: "2026-11-20", kind: "simple", category: "Event", comment: "Comedy Club" },
  { id: "evtseed-53", date: "2026-11-21", kind: "tournoi", subtype: "fft", level: "P25", comment: "" },
  { id: "evtseed-54", date: "2026-11-26", kind: "reservation", forWhom: "Bar: deci'dej", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-55", date: "2026-11-26", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-56", date: "2026-11-27", kind: "simple", category: "Event", comment: "COX" },
  { id: "evtseed-57", date: "2026-11-27", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi squash", comment: "" },
  { id: "evtseed-58", date: "2026-11-28", kind: "tournoi", subtype: "fft", level: "P500", comment: "" },
  { id: "evtseed-59", date: "2026-12-02", kind: "tournoi", subtype: "fft", level: "P50", comment: "" },
  { id: "evtseed-60", date: "2026-12-04", kind: "tournoi", subtype: "loisirs", loisirsType: "Tournoi 4 raquettes", comment: "" },
  { id: "evtseed-61", date: "2026-12-05", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-62", date: "2026-12-10", kind: "reservation", forWhom: "EPIDE 10h - 11h30", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-63", date: "2026-12-11", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "Montante/Descendante" },
  { id: "evtseed-64", date: "2026-12-12", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-65", date: "2026-12-18", kind: "simple", category: "Event", comment: "COX" },
  { id: "evtseed-66", date: "2026-12-18", kind: "tournoi", subtype: "loisirs", loisirsType: "Autres", comment: "montente descendante 4 ans du stadium" },
  { id: "evtseed-67", date: "2026-12-22", kind: "reservation", forWhom: "Bar: deci'apero", isBar: false, isSport: false, time: "", description: "", confirmed: false },
  { id: "evtseed-68", date: "2026-12-22", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
  { id: "evtseed-69", date: "2026-12-29", kind: "tournoi", subtype: "fft", level: "P100", comment: "" },
];

function hasAssignee(item, name) {
  const list = item.assignees || (item.assignee ? [item.assignee] : []);
  return list.includes(name) || list.includes("Tout le monde");
}

function commTypeKeyForEvent(e) {
  if (e.kind === "anniversaire") return "anniversaire";
  if (e.kind === "reservation") return "reservation";
  if (e.kind === "tournoi") return e.subtype === "fft" ? "tournoi_fft" : "tournoi_loisirs";
  return e.category || "Autre";
}
function commTypeKeyLabel(key) {
  const map = { anniversaire: "Anniversaire", reservation: "Réservation", tournoi_fft: "Tournoi FFT", tournoi_loisirs: "Tournoi loisirs" };
  return map[key] || key;
}

function summarizeEntry(e) {
  if (e.kind === "anniversaire") {
    const name = [e.firstName, e.lastName].filter(Boolean).join(" ");
    return "Anniversaire: " + (name || "?") + (e.slot ? " à " + e.slot : "");
  }
  if (e.kind === "reservation") {
    const types = [e.isBar && "bar", e.isSport && "sport"].filter(Boolean).join(" et ");
    return "Réservation: " + (e.forWhom || "?") + (types ? " " + types : "") + (e.time ? " à " + e.time : "");
  }
  if (e.kind === "tournoi") {
    if (e.subtype === "fft") {
      return "Tournoi FFT " + (e.level || "?") + (e.comment ? ": " + e.comment : "");
    }
    const label = e.loisirsType === "Autres" ? "Autres" + (e.comment ? " (" + e.comment + ")" : "") : e.loisirsType || "?";
    return "Tournoi loisirs: " + label;
  }
  return (e.category || "Évènement") + ": " + (e.comment || "");
}

const COMM_TYPES = [
  { key: "reseaux", label: "Réseaux sociaux", bg: "bg-fuchsia-100", text: "text-fuchsia-700" },
  { key: "mail", label: "Mail", bg: "bg-sky-100", text: "text-sky-700" },
  { key: "message", label: "Message", bg: "bg-amber-100", text: "text-amber-700" },
  { key: "application", label: "Application", bg: "bg-emerald-100", text: "text-emerald-700" },
  { key: "communaute", label: "Communauté", bg: "bg-violet-100", text: "text-violet-700" },
  { key: "autre", label: "Autre", bg: "bg-slate-100", text: "text-slate-600" },
];

function fmtDateFR(dateStr) {
  if (!dateStr) return "";
  const d = new Date(dateStr + "T00:00:00");
  if (isNaN(d.getTime())) return "";
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  return `${dd}/${mm}/${d.getFullYear()}`;
}

function commIsFullyDone(action) {
  return (action.channels || []).length > 0 && action.channels.every((c) => c.done);
}
function commActionStatus(action, todayISO, tomorrowISO) {
  if (commIsFullyDone(action)) return "done";
  const pending = (action.channels || [])
    .filter((c) => !c.done && c.date)
    .map((c) => c.date)
    .sort();
  if (pending.length === 0) return "neutral";
  const nearest = pending[0];
  if (nearest < todayISO) return "late";
  if (nearest === todayISO || nearest === tomorrowISO) return "soon";
  return "neutral";
}

const PRIORITIES = [
  { key: "haute", label: "Haute", bg: "bg-rose-100", text: "text-rose-700" },
  { key: "moyenne", label: "Moyenne", bg: "bg-amber-100", text: "text-amber-700" },
  { key: "faible", label: "Faible", bg: "bg-slate-100", text: "text-slate-500" },
];
const PRIORITY_RANK = { haute: 0, moyenne: 1, faible: 2 };

const ACTIONS_SEED = [
  { id: "a1", text: "Passer l'autolaveuse", freq: "Tous les dimanches" },
  { id: "a2", text: "Aspirateur squash & badminton", freq: "Mercredi, une semaine sur 2" },
  { id: "a3", text: "Ménage complet de l'entrepôt", freq: "1er mercredi tous les 2 mois" },
  { id: "a4", text: "Nettoyage des sols vestiaires au karcher", freq: "1er mardi du mois" },
  { id: "a5", text: "Nettoyage des parois vestiaire à l'anticalcaire", freq: "1er mardi du mois" },
  { id: "a6", text: "Check inventaire produit ménager", freq: "1er lundi du mois" },
  { id: "a7", text: "Rangement buanderie", freq: "1er lundi, tous les 2 mois" },
  { id: "a8", text: "Check niveau sel dans l'adoucisseur", freq: "Lundi, une semaine sur 2" },
  { id: "a9", text: "Check date de péremption étagère", freq: "1er lundi du mois" },
  { id: "a10", text: "Ménage complet de la cuisine", freq: "1er lundi du mois" },
].map((a) => ({ ...a, date: "", assignee: "", comment: "", done: false, doneBy: null, doneTs: null }));

const STOCK_SEED = [
  { id: "s1", group: "Bar", name: "Bière blonde" },
  { id: "s2", group: "Bar", name: "Vedett IPA" },
  { id: "s3", group: "Bar", name: "Filou" },
  { id: "s4", group: "Bar", name: "Kastel rouge" },
  { id: "s5", group: "Bar", name: "Desperados" },
  { id: "s6", group: "Bar", name: "Vin rouge" },
  { id: "s7", group: "Bar", name: "Vin blanc" },
  { id: "s8", group: "Bar", name: "Vin rosé" },
  { id: "s9", group: "Bar", name: "Jus orange" },
  { id: "s10", group: "Bar", name: "Jus ACE" },
  { id: "s11", group: "Bar", name: "Jus ananas" },
  { id: "s12", group: "Bar", name: "Limonade" },
  { id: "s13", group: "Bar", name: "Coca" },
  { id: "s14", group: "Bar", name: "Coca Zéro" },
  { id: "s15", group: "Bar", name: "Orangina" },
  { id: "s16", group: "Bar", name: "IceTea" },
  { id: "s17", group: "Bar", name: "Powerade" },
  { id: "s18", group: "Bar", name: "Red Bull" },
  { id: "s19", group: "Bar", name: "Sprite" },
  { id: "s20", group: "Bar", name: "Oasis" },
  { id: "s21", group: "Bar", name: "Bouteille d'eau" },
  { id: "s22", group: "Bar", name: "Limonade bouteille" },
  { id: "s23", group: "Bar", name: "Picon" },
  { id: "s24", group: "Cuisine", name: "Comté" },
  { id: "s25", group: "Cuisine", name: "Cabecou" },
  { id: "s26", group: "Cuisine", name: "Coppa" },
  { id: "s27", group: "Cuisine", name: "Spianata" },
  { id: "s28", group: "Cuisine", name: "Porceta" },
  { id: "s29", group: "Cuisine", name: "Saucisson" },
  { id: "s30", group: "Cuisine", name: "Jambon blanc" },
  { id: "s31", group: "Cuisine", name: "Pizza" },
  { id: "s32", group: "Cuisine", name: "Cossette mozza" },
  { id: "s33", group: "Cuisine", name: "Roquefort" },
  { id: "s34", group: "Cuisine", name: "Chèvre" },
  { id: "s35", group: "Cuisine", name: "Beurre micropain" },
  { id: "s36", group: "Cuisine", name: "Beurre" },
  { id: "s37", group: "Cuisine", name: "Boîte pizza" },
  { id: "s38", group: "Cuisine", name: "Origan" },
  { id: "s39", group: "Cuisine", name: "Cornichon" },
  { id: "s40", group: "Cuisine", name: "Olive" },
  { id: "s41", group: "Cuisine", name: "Champignon" },
  { id: "s42", group: "Cuisine", name: "Pain panini" },
  { id: "s43", group: "Cuisine", name: "Chips" },
  { id: "s44", group: "Cuisine", name: "Bonbon" },
];

function pct(minutes) {
  return Math.max(0, Math.min(100, (minutes / RANGE_TOTAL) * 100));
}
function fmtTime(m) {
  const h = Math.floor(m / 60) % 24;
  const mm = m % 60;
  return mm === 0 ? `${h}h` : `${h}h${String(mm).padStart(2, "0")}`;
}
function mondayOf(date) {
  const d = new Date(date);
  const day = d.getDay();
  const diff = (day === 0 ? -6 : 1) - day;
  d.setDate(d.getDate() + diff);
  d.setHours(0, 0, 0, 0);
  return d;
}
function addDays(date, n) {
  const d = new Date(date);
  d.setDate(d.getDate() + n);
  return d;
}
function isoDate(d) {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}
function fmtDayLabel(d) {
  const s = d.toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" });
  return s.charAt(0).toUpperCase() + s.slice(1);
}
function fmtShort(d) {
  return d.toLocaleDateString("fr-FR", { day: "numeric", month: "short" });
}
function sameDay(a, b) {
  return isoDate(a) === isoDate(b);
}
async function storageGet(key, fallback) {
  try {
    const { data, error } = await supabase.from("app_storage").select("value").eq("key", key).maybeSingle();
    if (error || !data) return fallback;
    return data.value;
  } catch (e) {
    return fallback;
  }
}
async function storageSet(key, value) {
  try {
    await supabase.from("app_storage").upsert({ key, value, updated_at: new Date().toISOString() });
  } catch (e) {
    // best effort
  }
}
async function storageDeleteByPrefix(prefix) {
  try {
    await supabase.from("app_storage").delete().like("key", prefix + "%");
  } catch (e) {
    // best effort
  }
}
async function storageListByPrefix(prefix) {
  try {
    const { data, error } = await supabase.from("app_storage").select("key, value").like("key", prefix + "%");
    if (error || !data) return [];
    return data;
  } catch (e) {
    return [];
  }
}

export default function App() {
  const [profile, setProfile] = useState({ name: "Équipe", role: "employe", generic: true });
  const [tabsSlot, setTabsSlot] = useState(null);
  const [hdrHidden, setHdrHidden] = useState(() => { try { return localStorage.getItem("hdr-hidden") === "1"; } catch (e) { return false; } });
  const toggleHdr = () => setHdrHidden((h) => { const n = !h; try { localStorage.setItem("hdr-hidden", n ? "1" : "0"); } catch (e) {} return n; });
  const [loginFor, setLoginFor] = useState(null);
  const [managerSession, setManagerSession] = useState(null);
  const [loginEmail, setLoginEmail] = useState("");
  const [loginPassword, setLoginPassword] = useState("");
  const [loginError, setLoginError] = useState("");
  const [loginLoading, setLoginLoading] = useState(false);
  const [now, setNow] = useState(new Date());
  const [actions, setActions] = useState([]);
  const [managerActions, setManagerActions] = useState([]);
  const [commActions, setCommActions] = useState([]);
  const [projects, setProjects] = useState([]);
  const [employees, setEmployees] = useState([]);
  const [markers, setMarkers] = useState([]);
  const [stockProducts, setStockProducts] = useState([]);
  const [stockChecked, setStockChecked] = useState([]);
  const [stockQty, setStockQty] = useState({});
  const [eventEntries, setEventEntries] = useState([]);
  const [eventGroups, setEventGroups] = useState([]);
  const [commDisabledTypes, setCommDisabledTypes] = useState([]);
  const [notes, setNotes] = useState([]);
  const [recTodo, setRecTodo] = useState([]);
  const [recComm, setRecComm] = useState([]);
  const [stockOthers, setStockOthers] = useState([]);
  const [commRules, setCommRules] = useState({ lead: 15, types: {} });
  const [activeTab, setActiveTab] = useState("planning");

  useEffect(() => {
    const t = setInterval(() => setNow(new Date()), 1000 * 15);
    return () => clearInterval(t);
  }, []);

  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setManagerSession(data.session));
    const { data: sub } = supabase.auth.onAuthStateChange((_event, session) => {
      setManagerSession(session);
    });
    return () => sub.subscription.unsubscribe();
  }, []);

  async function handleManagerLogin(e) {
    e.preventDefault();
    setLoginError("");
    setLoginLoading(true);
    const { error } = await supabase.auth.signInWithPassword({ email: loginEmail, password: loginPassword });
    setLoginLoading(false);
    if (error) {
      setLoginError("Email ou mot de passe incorrect.");
      return;
    }
    setLoginPassword("");
    if (loginFor) selectProfile(loginFor, "manager");
    setLoginFor(null);
  }

  async function handleManagerLogout() {
    await supabase.auth.signOut();
    setProfile({ name: "Équipe", role: "employe", generic: true });
    setLoginFor(null);
    setActiveTab((t) => (t === "reglages" || t === "cp" || t === "historique" ? "planning" : t));
  }
  function clickManager(name) {
    if (managerSession) selectProfile(name, "manager");
    else { setLoginFor(name); setLoginError(""); }
  }
  function selectGeneric() {
    setProfile({ name: "Équipe", role: "employe", generic: true });
    setLoginFor(null);
    setActiveTab((t) => (t === "reglages" || t === "cp" || t === "historique" ? "planning" : t));
  }

  useEffect(() => {
    (async () => {
      let a = await storageGet("actions-list", null);
      if (a === null) {
        a = ACTIONS_SEED;
        await storageSet("actions-list", a);
      }
      setActions(a);
    })();
    storageGet("manager-actions-list", []).then(setManagerActions);
    storageGet("communication-actions", []).then(setCommActions);
    storageGet("projects-list", []).then(setProjects);
    (async () => {
      let e = await storageGet("employees:v2", null);
      if (e === null) {
        e = EMPLOYEES_SEED;
        await storageSet("employees:v2", e);
      }
      setEmployees(e);
    })();
    (async () => {
      let m = await storageGet("day-markers:v2", null);
      if (m === null) {
        m = MARKERS_SEED;
        await storageSet("day-markers:v2", m);
      }
      setMarkers(m);
    })();
    (async () => {
      let sp = await storageGet("stock-products:v2", null);
      if (sp === null) {
        sp = STOCK_SEED;
        await storageSet("stock-products:v2", sp);
      }
      setStockProducts(sp);
    })();
    storageGet("stock-checked", []).then(setStockChecked);
    storageGet("stock-qty", {}).then(setStockQty);
    (async () => {
      let ee = await storageGet("event-entries:v2", null);
      if (ee === null) {
        ee = EVENT_ENTRIES_SEED;
        await storageSet("event-entries:v2", ee);
      }
      setEventEntries(ee);
    })();
    (async () => {
      let eg = await storageGet("event-groups:v2", null);
      if (eg === null) {
        eg = EVENT_GROUPS_SEED;
        await storageSet("event-groups:v2", eg);
      }
      setEventGroups(eg);
    })();
    storageGet("comm-disabled-types", []).then(setCommDisabledTypes);
    storageGet("notes-list", []).then(setNotes);
    storageGet("recurring-todo", []).then(setRecTodo);
    storageGet("recurring-comm", []).then(setRecComm);
    storageGet("stock-others", []).then(setStockOthers);
    storageGet("comm-rules", { lead: 15, types: {} }).then((r) => setCommRules(r && r.types ? r : { lead: 15, types: {} }));
  }, []);

  const saveActions = useCallback(async (next) => {
    setActions(next);
    await storageSet("actions-list", next);
  }, []);

  const saveManagerActions = useCallback(async (next) => {
    setManagerActions(next);
    await storageSet("manager-actions-list", next);
  }, []);

  const saveCommActions = useCallback(async (next) => {
    setCommActions(next);
    await storageSet("communication-actions", next);
  }, []);

  const saveProjects = useCallback(async (next) => {
    setProjects(next);
    await storageSet("projects-list", next);
  }, []);

  const saveEmployees = useCallback(async (next) => {
    setEmployees(next);
    await storageSet("employees:v2", next);
  }, []);

  const saveMarkers = useCallback(async (next) => {
    setMarkers(next);
    await storageSet("day-markers:v2", next);
  }, []);

  const saveStockProducts = useCallback(async (next) => {
    setStockProducts(next);
    await storageSet("stock-products:v2", next);
  }, []);

  const saveStockChecked = useCallback(async (next) => {
    setStockChecked(next);
    await storageSet("stock-checked", next);
  }, []);

  const saveStockQty = useCallback(async (next) => {
    setStockQty(next);
    await storageSet("stock-qty", next);
  }, []);

  const saveEventEntries = useCallback(async (next) => {
    setEventEntries(next);
    await storageSet("event-entries:v2", next);
  }, []);

  const saveEventGroups = useCallback(async (next) => {
    setEventGroups(next);
    await storageSet("event-groups:v2", next);
  }, []);

  const saveCommDisabledTypes = useCallback(async (next) => {
    setCommDisabledTypes(next);
    await storageSet("comm-disabled-types", next);
  }, []);

  const saveNotes = useCallback(async (next) => {
    setNotes(next);
    await storageSet("notes-list", next);
  }, []);

  const runRecurring = useCallback(async () => {
    const today = isoDate(new Date());
    const recT = (await storageGet("recurring-todo", [])) || [];
    if (recT.length) {
      const team = (await storageGet("actions-list", [])) || [];
      const mgr = (await storageGet("manager-actions-list", [])) || [];
      const rT = generateFromRecs(recT.filter((r) => r.list !== "managers"), team, today, buildTodoFromRec, (x) => !x.done);
      const rM = generateFromRecs(recT.filter((r) => r.list === "managers"), mgr, today, buildTodoFromRec, (x) => !x.done);
      if (rT.changed || rM.changed) {
        if (rT.created.length) await saveActions([...team, ...rT.created]);
        if (rM.created.length) await saveManagerActions([...mgr, ...rM.created]);
        const merged = recT.map((r) => rT.recs.find((x) => x.id === r.id) || rM.recs.find((x) => x.id === r.id) || r);
        setRecTodo(merged);
        await storageSet("recurring-todo", merged);
      }
    }
    const recC = (await storageGet("recurring-comm", [])) || [];
    if (recC.length) {
      const comm = (await storageGet("communication-actions", [])) || [];
      const rC = generateFromRecs(recC, comm, today, buildCommFromRec, (x) => !commIsFullyDone(x));
      if (rC.changed) {
        if (rC.created.length) await saveCommActions([...comm, ...rC.created]);
        setRecComm(rC.recs);
        await storageSet("recurring-comm", rC.recs);
      }
    }
    // Migration unique : les actions déjà terminées passent en archives, les autres restent actives
    if (!(await storageGet("comm-archive-v2", false))) {
      const cm = (await storageGet("communication-actions", [])) || [];
      if (cm.length) await saveCommActions(cm.map((x) => (x.archived === undefined ? { ...x, archived: commIsFullyDone(x) } : x)));
      await storageSet("comm-archive-v2", true);
    }
    // Règles de communication : création automatique avant la 1re action
    const rules = await storageGet("comm-rules", null);
    if (rules && rules.types) {
      const evs = (await storageGet("event-entries:v2", [])) || [];
      const disabled = (await storageGet("comm-disabled-types", [])) || [];
      const doneIds = (await storageGet("comm-auto-done", [])) || [];
      const comm = (await storageGet("communication-actions", [])) || [];
      const lead = rules.lead ?? 15;
      const created = [];
      const newDone = [...doneIds];
      evs.forEach((ev) => {
        if (!ev.date || ev.date < today || newDone.includes(ev.id)) return;
        const key = commTypeKeyForEvent(ev);
        if (disabled.includes(key)) return;
        const r = rules.types[key];
        if (!r || !r.channels || r.channels.length === 0) return;
        const label = summarizeEntry(ev);
        if (comm.some((a) => a.eventId === ev.id) || comm.some((a) => a.eventDate === ev.date && a.eventLabel === label) || created.some((a) => a.eventDate === ev.date && a.eventLabel === label)) { newDone.push(ev.id); return; }
        const maxDays = Math.max(...r.channels.map((c) => Number(c.daysBefore) || 0));
        const first = isoDate(addDays(parseISODate(ev.date), -maxDays));
        const createFrom = isoDate(addDays(parseISODate(first), -lead));
        if (today < createFrom) return;
        created.push({
          id: "auto-" + ev.id,
          eventId: ev.id,
          eventDate: ev.date,
          eventLabel: summarizeEntry(ev),
          channels: r.channels.map((c) => ({ key: c.key, label: "", date: isoDate(addDays(parseISODate(ev.date), -(Number(c.daysBefore) || 0))), done: false })),
          assignee: r.assignee || "Tout le monde",
          comment: "",
          archived: false,
          createdBy: "Règles de communication",
          createdTs: Date.now(),
        });
        newDone.push(ev.id);
      });
      // Nettoyage : doublons créés automatiquement (même évènement/date/libellé), jamais touchés
      const seen = new Set();
      let removed = false;
      const merged = [...comm, ...created].filter((x) => {
        const k = x.eventDate + "|" + x.eventLabel;
        const untouched = x.createdBy === "Règles de communication" && !x.comment && (x.channels || []).every((c) => !c.done);
        if (seen.has(k) && untouched) { removed = true; return false; }
        seen.add(k);
        return true;
      });
      if (created.length || removed) await saveCommActions(merged);
      if (newDone.length !== doneIds.length) await storageSet("comm-auto-done", newDone);
    }
  }, [saveActions, saveManagerActions, saveCommActions]);

  const saveStockOthers = useCallback(async (next) => {
    setStockOthers(next);
    await storageSet("stock-others", next);
  }, []);

  const saveCommRules = useCallback(async (next) => {
    setCommRules(next);
    await storageSet("comm-rules", next);
    await runRecurring();
  }, [runRecurring]);

  const saveRecTodo = useCallback(async (next) => {
    setRecTodo(next);
    await storageSet("recurring-todo", next);
    await runRecurring();
  }, [runRecurring]);
  const saveRecComm = useCallback(async (next) => {
    setRecComm(next);
    await storageSet("recurring-comm", next);
    await runRecurring();
  }, [runRecurring]);

  const [planVer, setPlanVer] = useState(0);
  // Renomme (newName) ou supprime (newName = null) une personne partout : planning, congés, to do, communication, récurrences, règles
  async function cascadeEmployee(oldName, newName) {
    const ALL = "Tout le monde";
    const mapNames = (arr) => { const out = []; for (const n of arr || []) { const v = n === oldName ? newName : n; if (v && !out.includes(v)) out.push(v); } return out; };
    const fixAssignees = (a) => {
      let r = a;
      if ((a.assignees || []).includes(oldName)) { const l = mapNames(a.assignees); r = { ...r, assignees: l.length ? l : [ALL] }; }
      if (a.assignee === oldName) r = { ...r, assignee: newName || ALL };
      if (a.doneBy === oldName) r = { ...r, doneBy: newName || null };
      return r;
    };
    const touches = (a) => (a.assignees || []).includes(oldName) || a.assignee === oldName || a.doneBy === oldName;
    if ((actions || []).some(touches)) await saveActions(actions.map(fixAssignees));
    if ((managerActions || []).some(touches)) await saveManagerActions(managerActions.map(fixAssignees));
    if ((commActions || []).some((a) => touches(a) || (a.channels || []).some((c) => c.doneBy === oldName))) {
      await saveCommActions(commActions.map((a) => ({ ...fixAssignees(a), channels: (a.channels || []).map((c) => (c.doneBy === oldName ? { ...c, doneBy: newName || null } : c)) })));
    }
    if ((recTodo || []).some(touches)) await saveRecTodo(recTodo.map(fixAssignees));
    if ((recComm || []).some(touches)) await saveRecComm(recComm.map(fixAssignees));
    const types = (commRules && commRules.types) || {};
    if (Object.values(types).some((t) => t && t.assignee === oldName)) {
      const nt = {};
      Object.keys(types).forEach((k) => { nt[k] = types[k] && types[k].assignee === oldName ? { ...types[k], assignee: newName || ALL } : types[k]; });
      await saveCommRules({ ...commRules, types: nt });
    }
    if ((markers || []).some((m) => m.employee === oldName)) {
      await saveMarkers(newName ? markers.map((m) => (m.employee === oldName ? { ...m, employee: newName } : m)) : markers.filter((m) => m.employee !== oldName));
    }
    const rows = await storageListByPrefix("planning:");
    for (const row of rows) {
      const arr = Array.isArray(row.value) ? row.value : null;
      if (!arr || !arr.some((x) => x.employee === oldName)) continue;
      await storageSet(row.key, newName ? arr.map((x) => (x.employee === oldName ? { ...x, employee: newName } : x)) : arr.filter((x) => x.employee !== oldName));
    }
    setPlanVer((v) => v + 1);
    if (profile && profile.name === oldName) {
      if (newName) setProfile({ ...profile, name: newName });
      else setProfile({ name: "Équipe", role: "employe", generic: true });
    }
  }

  const todayKey = isoDate(now);
  useEffect(() => {
    const t = setTimeout(() => runRecurring(), 700);
    return () => clearTimeout(t);
  }, [todayKey, runRecurring, eventEntries]);

  function selectProfile(name, role) {
    setProfile({ name, role });
    setLoginFor(null);
    if (role !== "manager" && (activeTab === "reglages" || activeTab === "cp" || activeTab === "historique")) setActiveTab("planning");
  }

  const isManager = profile && profile.role === "manager";
  const dateLabel = now.toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" });
  const oswald = { fontFamily: "'Oswald', sans-serif" };
  const wide = activeTab === "planning" || activeTab === "evenement";

  return (
    <div className="min-h-screen bg-slate-100" style={{ "--hdr": hdrHidden ? "24px" : "100px" }}>
      <style>{"@import url('https://fonts.googleapis.com/css2?family=Oswald:wght@500;700&display=swap'); :root{--hdr:100px} .evt-layout{display:block} .cal-cell{min-height:84px;padding:2px!important} .cal-chips{display:flex;flex-direction:column} .cal-plus{display:none} .cal-dots{display:none} .cal-plan{display:none} .cal-chip{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:3;overflow:hidden;word-break:break-word;font-size:9.5px;line-height:11px;padding:0 2px} .day-evt{width:9rem} .wide-main{max-width:none} .day-tl{min-width:700px} @media (min-width:1024px){ .evt-layout{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,2fr);gap:24px;align-items:start} .cal-cell{min-height:118px;padding:4px!important} .cal-plus{display:flex} .cal-plan{display:flex!important} .cal-chip{-webkit-line-clamp:1;font-size:11px;line-height:16px;padding:0 4px} .day-evt{width:15rem} .wide-main{width:90%} .day-tl{min-width:520px} .plan-layout{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr);gap:24px;align-items:start} .plan-side{position:sticky;top:calc(var(--hdr) + 130px);max-height:calc(100vh - var(--hdr) - 140px);overflow-y:auto} .evt-cal{order:2;position:sticky;top:calc(var(--hdr) + 10px);max-height:calc(100vh - var(--hdr) - 20px);overflow-y:auto} .evt-side{order:1} .day-evt .text-xs{font-size:.85rem;line-height:1.25rem} }"}</style>

      <header className="sticky top-0" style={{ background: "linear-gradient(135deg, #064e3b, #022c22)", zIndex: 40 }}>
        {hdrHidden && (
          <button onClick={toggleHdr} title="Afficher la barre" aria-label="Afficher la barre" className="w-full flex items-center justify-center text-emerald-200" style={{ height: "24px" }}>
            <ChevronDown size={18} />
          </button>
        )}
        <div style={{ display: hdrHidden ? "none" : "block" }}>
        <div className="mx-auto flex items-center justify-between wide-main px-4" style={{ height: "56px" }}>
          <div className="relative flex-1 min-w-0 mr-3">
            <div className="flex items-center gap-1.5 overflow-x-auto whitespace-nowrap py-0.5" style={{ scrollbarWidth: "none" }}>
              {employees.map((e) => (
                <ProfileChip key={e.id} label={e.name} active={!profile.generic && profile.role === "employe" && profile.name === e.name} onClick={() => (!profile.generic && profile.role === "employe" && profile.name === e.name ? selectGeneric() : selectProfile(e.name, "employe"))} />
              ))}
              <span className="w-px h-5 bg-emerald-600 mx-1 shrink-0" />
              {MANAGERS.map((n) => (
                <ProfileChip key={n} label={n} manager active={profile.role === "manager" && profile.name === n} onClick={() => clickManager(n)} />
              ))}
              {(activeTab === "todo" || activeTab === "communication") && (
                <span className="shrink-0 text-emerald-300 ml-2" style={{ fontSize: "10px" }}>pour filtrer, sélectionner la personne</span>
              )}
              {managerSession && (
                <button onClick={handleManagerLogout} className="shrink-0 text-xs text-emerald-300 underline ml-1">Déconnexion</button>
              )}
            </div>
            {loginFor && (
              <>
                <div className="fixed inset-0 z-40" onClick={() => setLoginFor(null)} />
                <div className="absolute left-0 top-full mt-2 w-72 bg-white rounded-xl shadow-lg border border-slate-200 z-50 overflow-hidden">
                  <div className="px-4 py-2 text-xs font-bold text-slate-400 uppercase tracking-wide">Connexion manager · {loginFor}</div>
                  <form onSubmit={handleManagerLogin} className="p-3 pt-1">
                    <label className="text-xs font-semibold text-slate-500 mb-1 block">Email</label>
                    <input type="email" required value={loginEmail} onChange={(e) => setLoginEmail(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-2" />
                    <label className="text-xs font-semibold text-slate-500 mb-1 block">Mot de passe</label>
                    <input type="password" required value={loginPassword} onChange={(e) => setLoginPassword(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-2" />
                    {loginError && <div className="text-rose-600 text-xs mb-2">{loginError}</div>}
                    <button type="submit" disabled={loginLoading} className="w-full py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">
                      {loginLoading ? "Connexion…" : "Se connecter"}
                    </button>
                  </form>
                </div>
              </>
            )}
          </div>

          <div className="flex items-center gap-3">
            <div className="text-right">
              <div className="text-white font-bold tracking-wide leading-none" style={oswald}>LE STADIUM</div>
              <div className="text-emerald-300 text-xs uppercase tracking-widest mt-1">Team</div>
            </div>
            <img src={LOGO_B64} alt="Le Stadium" style={{ height: "40px", width: "auto" }} />
            <button onClick={toggleHdr} title="Masquer la barre" aria-label="Masquer la barre" className="p-1 rounded text-emerald-200 border border-emerald-700"><ChevronUp size={18} /></button>
          </div>
        </div>
        <div ref={setTabsSlot} className="mx-auto wide-main px-3" style={{ height: "44px" }} />
        </div>
      </header>

      <main className={"mx-auto px-3 sm:px-4 py-5" + (wide ? " wide-main" : "")} style={wide ? undefined : { maxWidth: "64rem" }}>
        {!profile && (
          <div className="text-center py-16">
            <div className="w-16 h-16 rounded-2xl bg-emerald-100 text-emerald-700 flex items-center justify-center mx-auto mb-4">
              <Users size={28} />
            </div>
            <div className="text-lg font-bold text-emerald-900" style={oswald}>Bienvenue</div>
            <p className="text-slate-500 mt-1">Sélectionnez votre profil en haut à gauche pour commencer.</p>
          </div>
        )}

        {profile && (
          <AppBody planVer={planVer} cascadeEmployee={cascadeEmployee} tabsSlot={tabsSlot} stockOthers={stockOthers} saveStockOthers={saveStockOthers} commRules={commRules} saveCommRules={saveCommRules} recTodo={recTodo} saveRecTodo={saveRecTodo} recComm={recComm} saveRecComm={saveRecComm} profile={profile} isManager={isManager} activeTab={activeTab} setActiveTab={setActiveTab} oswald={oswald} actions={actions} saveActions={saveActions} managerActions={managerActions} saveManagerActions={saveManagerActions} commActions={commActions} saveCommActions={saveCommActions} projects={projects} saveProjects={saveProjects} employees={employees} saveEmployees={saveEmployees} markers={markers} saveMarkers={saveMarkers} stockProducts={stockProducts} saveStockProducts={saveStockProducts} stockChecked={stockChecked} saveStockChecked={saveStockChecked} stockQty={stockQty} saveStockQty={saveStockQty} eventEntries={eventEntries} saveEventEntries={saveEventEntries} eventGroups={eventGroups} saveEventGroups={saveEventGroups} commDisabledTypes={commDisabledTypes} saveCommDisabledTypes={saveCommDisabledTypes} notes={notes} saveNotes={saveNotes} />
        )}
      </main>
    </div>
  );
}

function AppBody({ planVer, cascadeEmployee, tabsSlot, stockOthers, saveStockOthers, commRules, saveCommRules, recTodo, saveRecTodo, recComm, saveRecComm, profile, isManager, activeTab, setActiveTab, oswald, actions, saveActions, managerActions, saveManagerActions, commActions, saveCommActions, projects, saveProjects, employees, saveEmployees, markers, saveMarkers, stockProducts, saveStockProducts, stockChecked, saveStockChecked, stockQty, saveStockQty, eventEntries, saveEventEntries, eventGroups, saveEventGroups, commDisabledTypes, saveCommDisabledTypes, notes, saveNotes }) {
  const todayISO = isoDate(new Date());
  const pendingOwnActions = actions.filter((a) => !a.done && hasAssignee(a, profile.name)).length;
  const pendingManagerActions = isManager ? managerActions.filter((a) => !a.done && hasAssignee(a, profile.name)).length : 0;
  const overdueProjects = projects.filter((p) => p.dueDate && p.status !== "termine" && p.dueDate < todayISO && hasAssignee(p, profile.name)).length;
  const pendingActions = pendingOwnActions + pendingManagerActions + overdueProjects;
  const tomorrowISO = isoDate(addDays(new Date(), 1));
  const commLate = commActions.filter((a) => commActionStatus(a, todayISO, tomorrowISO) === "late").length;
  const commSoon = commActions.filter((a) => commActionStatus(a, todayISO, tomorrowISO) === "soon").length;
  const tabs = [
    { key: "planning", label: "Planning" },
    { key: "evenement", label: "Événement" },
    { key: "tournoi", label: "Tournoi" },
    { key: "ouverture", label: "Ouverture" },
    { key: "fermeture", label: "Fermeture" },
    { key: "todo", label: "To do", badge: pendingActions },
    { key: "communication", label: "Communication", redBadge: commLate, orangeBadge: commSoon },
    { key: "stock", label: "Stock", badge: stockChecked.length + stockOthers.length },
  ];
  if (isManager) {
    tabs.push({ key: "cp", label: "CP" });
    tabs.push({ key: "historique", label: "Historique" });
    tabs.push({ key: "reglages", label: "Réglages" });
  }
  tabs.push({ key: "notes", label: "Note" });

  return (
    <div>
      {tabsSlot && createPortal(
      <div className="flex gap-1 h-full items-end overflow-x-auto whitespace-nowrap pr-4" style={{ scrollbarWidth: "none" }}>
        {tabs.map((t) => (
          <button
            key={t.key}
            onClick={() => setActiveTab(t.key)}
            className={"relative px-3 pb-2 pt-3 font-semibold text-sm border-b-2 shrink-0 " + (activeTab === t.key ? "border-amber-400 text-white" : "border-transparent text-emerald-200")}
            style={oswald}
          >
            {t.label}
            {t.badge > 0 && (
              <span className="absolute -top-0.5 -right-2 bg-rose-500 text-white rounded-full flex items-center justify-center font-bold" style={{ width: "16px", height: "16px", fontSize: "9px" }}>
                {t.badge}
              </span>
            )}
            {t.dot && (
              <span className="absolute -top-0.5 -right-1.5 bg-rose-500 rounded-full" style={{ width: "9px", height: "9px" }} />
            )}
            {(t.redBadge > 0 || t.orangeBadge > 0) && (
              <span className="absolute -top-0.5 -right-2 flex items-center gap-1">
                {t.redBadge > 0 && (
                  <span className="bg-rose-500 text-white rounded-full flex items-center justify-center font-bold" style={{ width: "16px", height: "16px", fontSize: "9px" }}>
                    {t.redBadge}
                  </span>
                )}
                {t.orangeBadge > 0 && (
                  <span className="bg-orange-500 text-white rounded-full flex items-center justify-center font-bold" style={{ width: "16px", height: "16px", fontSize: "9px" }}>
                    {t.orangeBadge}
                  </span>
                )}
              </span>
            )}
          </button>
        ))}
      </div>
      , tabsSlot)}

      {activeTab === "planning" && <PlanningTab key={planVer} profile={profile} isManager={isManager} oswald={oswald} employees={employees} markers={markers} saveMarkers={saveMarkers} eventEntries={eventEntries} actions={actions} commActions={commActions} />}
      {activeTab === "evenement" && <EvenementTab employees={employees} profile={profile} actions={actions} saveActions={saveActions} eventEntries={eventEntries} saveEventEntries={saveEventEntries} eventGroups={eventGroups} oswald={oswald} />}
      {activeTab === "communication" && <CommunicationTab profile={profile} isManager={isManager} commActions={commActions} saveCommActions={saveCommActions} eventEntries={eventEntries} eventGroups={eventGroups} employees={employees} commDisabledTypes={commDisabledTypes} commRules={commRules} saveCommRules={saveCommRules} recComm={recComm} saveRecComm={saveRecComm} oswald={oswald} />}
      {activeTab === "ouverture" && <ChecklistTab type="ouverture" title="Process ouverture" seed={OUVERTURE_SEED} isManager={isManager} profile={profile} oswald={oswald} />}
      {activeTab === "fermeture" && <ChecklistTab type="fermeture" title="Process fermeture" seed={FERMETURE_SEED} isManager={isManager} profile={profile} oswald={oswald} />}
      {activeTab === "todo" && <TodoTab recTodo={recTodo} saveRecTodo={saveRecTodo} profile={profile} isManager={isManager} actions={actions} saveActions={saveActions} managerActions={managerActions} saveManagerActions={saveManagerActions} projects={projects} saveProjects={saveProjects} employees={employees} oswald={oswald} />}
      {activeTab === "stock" && <StockTab products={stockProducts} saveProducts={saveStockProducts} checked={stockChecked} saveChecked={saveStockChecked} qty={stockQty} saveQty={saveStockQty} others={stockOthers} saveOthers={saveStockOthers} oswald={oswald} />}
      {activeTab === "cp" && isManager && <CPTab markers={markers} employees={employees} oswald={oswald} />}
      {activeTab === "historique" && isManager && <HistoriqueTab oswald={oswald} />}
      {activeTab === "reglages" && isManager && <SettingsTab onCascade={cascadeEmployee} eventEntries={eventEntries} employees={employees} saveEmployees={saveEmployees} eventGroups={eventGroups} saveEventGroups={saveEventGroups} saveActions={saveActions} saveEventEntries={saveEventEntries} commDisabledTypes={commDisabledTypes} saveCommDisabledTypes={saveCommDisabledTypes} oswald={oswald} />}
      {activeTab === "notes" && <NotesTab profile={profile} notes={notes} saveNotes={saveNotes} oswald={oswald} />}
      {activeTab === "tournoi" && <TournoiTab />}
    </div>
  );
}

/* ---------------- COMMUNICATION ---------------- */

function CommunicationTab({ profile, isManager, commActions, saveCommActions, eventEntries, eventGroups, employees, commDisabledTypes, commRules, saveCommRules, recComm, saveRecComm, oswald }) {
  const [modal, setModal] = useState(null);
  const [showArchive, setShowArchive] = useState(false);
  const [rulesOpen, setRulesOpen] = useState(false);
  const [recOpen, setRecOpen] = useState(false);
  const [smsOpen, setSmsOpen] = useState(false);
  const [calView, setCalView] = useState("week");
  const [calAnchor, setCalAnchor] = useState(new Date());
  const allNames = [...employees.filter((e) => e.doesComm).map((e) => e.name), ...MANAGERS];
  const todayISO = isoDate(new Date());
  const tomorrowISO = isoDate(addDays(new Date(), 1));
  const monthAheadISO = isoDate(addDays(new Date(), 30));

  function actionStatus(action) {
    return commActionStatus(action, todayISO, tomorrowISO);
  }

  const [personFilter, setPersonFilter] = useState("all");
  const isFor = (a, n) => a.assignee === n || a.assignee === "Tout le monde";
  const sortedAll = [...commActions].sort((a, b) => (a.eventDate || "9999").localeCompare(b.eventDate || "9999"));
  const sorted = personFilter === "all" ? sortedAll : sortedAll.filter((a) => isFor(a, personFilter));
  const todo = sorted.filter((a) => a.archived !== true);
  const done = sorted.filter((a) => a.archived === true);
  const pendingAll = sortedAll.filter((a) => a.archived !== true && !commIsFullyDone(a));
  const counterNames = [...new Set([...allNames, ...commActions.map((a) => a.assignee).filter((n) => n && n !== "Tout le monde")])];
  const counterItems = counterNames.map((n) => {
    const mine = pendingAll.filter((a) => isFor(a, n));
    return { name: n, count: mine.length, late: mine.some((a) => commActionStatus(a, todayISO, tomorrowISO) === "late") };
  });

  async function toggleArchive(action) {
    await saveCommActions(commActions.map((a) => (a.id === action.id ? { ...a, archived: !(a.archived === true) } : a)));
  }
  async function deleteRow(action) {
    if (!window.confirm("Supprimer cette action de communication ?")) return;
    await saveCommActions(commActions.filter((a) => a.id !== action.id));
  }

  async function toggleChannelDone(action, channelKey) {
    const next = commActions.map((a) =>
      a.id === action.id
        ? {
            ...a,
            channels: a.channels.map((c) =>
              c.key === channelKey
                ? { ...c, done: !c.done, doneBy: !c.done ? profile.name : null, doneTs: !c.done ? Date.now() : null }
                : c
            ),
          }
        : a
    );
    await saveCommActions(next);
  }

  async function handleSave(data) {
    let next;
    if (modal.mode === "add") {
      const id = "comm-" + Date.now();
      next = [...commActions, { id, ...data, archived: false, createdBy: profile.name, createdTs: Date.now() }];
    } else {
      next = commActions.map((a) => (a.id === modal.id ? { ...a, ...data } : a));
    }
    await saveCommActions(next);
    setModal(null);
  }
  async function handleDelete() {
    await saveCommActions(commActions.filter((a) => a.id !== modal.id));
    setModal(null);
  }

  function createFromEvent(e) {
    const existing = commActions.find((a) => a.eventId === e.id);
    if (existing) { setModal({ mode: "edit", ...existing }); return; }
    const r = (commRules.types || {})[commTypeKeyForEvent(e)];
    const chans = r && r.channels ? r.channels.map((c) => ({ key: c.key, label: "", date: isoDate(addDays(parseISODate(e.date), -(Number(c.daysBefore) || 0))), done: false })) : [];
    setModal({ mode: "add", id: null, eventId: e.id, eventDate: e.date, eventLabel: summarizeEntry(e), channels: chans, assignee: (r && r.assignee) || "Tout le monde", comment: "" });
  }

  const upcomingEvents = eventEntries.filter((e) => e.date >= todayISO && e.date <= monthAheadISO).sort((a, b) => a.date.localeCompare(b.date));

  return (
    <div>
      <div className="flex items-center justify-between mb-3">
        <div>
          <div className="font-bold text-emerald-900" style={oswald}>Communication</div>
          <div className="text-xs text-slate-400">Planning éditorial autour des évènements</div>
        </div>
        <div className="flex flex-wrap gap-1.5 justify-end">
        {isManager && (
          <button onClick={() => setRulesOpen(true)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 bg-white rounded-lg px-3 py-1.5 flex items-center gap-1 shrink-0">
            <Settings2 size={14} /> Réglage communication
          </button>
        )}
        <button onClick={() => setSmsOpen(true)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 bg-white rounded-lg px-3 py-1.5 flex items-center gap-1 shrink-0">
          <Send size={14} /> Com SMS
        </button>
        <button onClick={() => setRecOpen(true)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 bg-white rounded-lg px-3 py-1.5 flex items-center gap-1 shrink-0">
          <Repeat size={14} /> Programmation{recComm.length > 0 ? " (" + recComm.length + ")" : ""}
        </button>
        <button
          onClick={() => setModal({ mode: "add", id: null, eventId: "", eventDate: todayISO, eventLabel: "", channels: [], assignee: "Tout le monde", comment: "" })}
          className="text-xs font-semibold text-white bg-emerald-600 rounded-lg px-3 py-1.5 flex items-center gap-1 shrink-0"
        >
          <Plus size={14} /> Nouvelle communication
        </button>
        </div>
      </div>

      <CommCalendar commActions={commActions} view={calView} setView={setCalView} anchor={calAnchor} setAnchor={setCalAnchor} onEdit={(a) => setModal({ mode: "edit", ...a })} oswald={oswald} />

      <PersonCounters items={counterItems} selected={personFilter} onSelect={setPersonFilter} total={pendingAll.length} totalLate={pendingAll.some((a) => commActionStatus(a, todayISO, tomorrowISO) === "late")} employees={employees} />

      {todo.length === 0 ? (
        <div className="text-center text-slate-400 py-6 text-sm">Aucune communication en attente.</div>
      ) : (
        <div className="space-y-1.5 mb-3">
          {todo.map((a) => (
            <CommRow key={a.id} action={a} status={actionStatus(a)} employees={employees} onArchive={() => toggleArchive(a)} onDelete={() => deleteRow(a)} onToggleChannel={(k) => toggleChannelDone(a, k)} onEdit={() => setModal({ mode: "edit", ...a })} />
          ))}
        </div>
      )}

      {done.length > 0 && (
        <div>
          <button onClick={() => setShowArchive((s) => !s)} className="text-xs font-semibold text-slate-400 mb-2">
            {showArchive ? "Masquer" : "Voir"} les archives ({done.length})
          </button>
          {showArchive && (
            <div className="space-y-1.5 mb-3">
              {done.map((a) => (
                <CommRow key={a.id} action={a} status="done" archived employees={employees} onArchive={() => toggleArchive(a)} onDelete={() => deleteRow(a)} onToggleChannel={(k) => toggleChannelDone(a, k)} onEdit={() => setModal({ mode: "edit", ...a })} />
              ))}
            </div>
          )}
        </div>
      )}

      <div className="mt-5">
        <div className="text-xs font-bold text-slate-400 uppercase tracking-wide mb-2">Rappel — évènements du mois à venir</div>
        {upcomingEvents.length === 0 ? (
          <div className="text-center text-slate-400 py-6 text-sm">Aucun évènement dans le mois à venir.</div>
        ) : (
          <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100">
            {upcomingEvents.map((e) => {
              const d = new Date(e.date + "T00:00:00");
              const label = DAY_SHORT[(d.getDay() + 6) % 7] + " " + String(d.getDate()).padStart(2, "0");
              return (
                <button key={e.id} onClick={() => createFromEvent(e)} className="w-full text-left px-3 py-2 flex items-start gap-2 hover:bg-emerald-50">
                  <span className="text-xs font-bold text-slate-400 w-14 shrink-0">{label}</span>
                  <span className="text-xs text-slate-600 flex-1">{summarizeEntry(e)}</span>
                  {commActions.some((a) => a.eventId === e.id) ? (
                    <span className="text-xs text-emerald-600 font-semibold shrink-0 flex items-center gap-0.5"><Check size={12} /> Com créée</span>
                  ) : (
                    <span className="text-xs text-emerald-700 font-semibold shrink-0 flex items-center gap-0.5"><Plus size={12} /> Créer une com</span>
                  )}
                </button>
              );
            })}
          </div>
        )}
      </div>

      {smsOpen && <SmsBroadcastModal oswald={oswald} onClose={() => setSmsOpen(false)} />}
      {rulesOpen && <CommRulesModal rules={commRules} saveRules={saveCommRules} eventGroups={eventGroups} allNames={allNames} oswald={oswald} onClose={() => setRulesOpen(false)} />}
      {recOpen && <RecurringModal kind="comm" rules={commRules} saveRules={saveCommRules} eventGroups={eventGroups} recs={recComm} saveRecs={saveRecComm} allNames={allNames} employees={employees} isManager={isManager} oswald={oswald} onClose={() => setRecOpen(false)} />}
      {modal && <CommModal modal={modal} onClose={() => setModal(null)} onSave={handleSave} onDelete={handleDelete} eventEntries={eventEntries} allNames={allNames} commDisabledTypes={commDisabledTypes} oswald={oswald} />}
    </div>
  );
}

function SmsBroadcastModal({ oswald, onClose }) {
  const [numbersText, setNumbersText] = useState("");
  const [message, setMessage] = useState("");
  const [photo, setPhoto] = useState(null);
  const [preview, setPreview] = useState("");
  const [info, setInfo] = useState("");
  const numbers = useMemo(() => {
    const found = numbersText.match(/\+?\d[\d .\-]{7,}\d/g) || [];
    const clean = found.map((n) => {
      let x = n.replace(/[ .\-]/g, "");
      if (x.startsWith("00")) x = "+" + x.slice(2);
      return x;
    });
    return [...new Set(clean)];
  }, [numbersText]);
  const isIOS = /iPhone|iPad|iPod/i.test(navigator.userAgent || "");
  const href = "sms:" + numbers.join(",") + (isIOS ? "&" : "?") + "body=" + encodeURIComponent(message);

  function pickPhoto(e) {
    const f = e.target.files && e.target.files[0];
    setPhoto(f || null);
    setPreview(f ? URL.createObjectURL(f) : "");
    setInfo("");
  }
  async function copyNumbers() {
    try {
      await navigator.clipboard.writeText(numbers.join(", "));
      return true;
    } catch (e) {
      return false;
    }
  }
  async function sendWithPhoto() {
    const ok = await copyNumbers();
    try {
      if (navigator.canShare && navigator.canShare({ files: [photo] })) {
        await navigator.share({ files: [photo], text: message });
        setInfo(ok ? "Choisissez Messages, puis collez les numéros (déjà copiés) dans les destinataires." : "Choisissez Messages, puis ajoutez les destinataires.");
        return;
      }
    } catch (e) {
      if (e && e.name === "AbortError") return;
    }
    setInfo("Ce navigateur ne peut pas joindre une photo. Ouvrez l'appli sur votre téléphone, ou envoyez le texte puis ajoutez la photo à la main dans Messages." + (ok ? " Les numéros sont copiés." : ""));
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "480px", maxHeight: "90vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-1">
          <div className="font-bold text-emerald-900 flex items-center gap-1.5" style={oswald}><Send size={16} /> Com SMS</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        <p className="text-xs text-slate-400 mb-3">Collez une liste de numéros, écrivez le message, puis ouvrez-le dans votre application Messages. Les destinataires verront la conversation de groupe.</p>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Numéros (un par ligne, ou séparés par des virgules)</label>
        <textarea value={numbersText} onChange={(e) => setNumbersText(e.target.value)} rows={4} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-1" placeholder={"06 12 34 56 78\n07 98 76 54 32"} />
        <div className="text-xs text-slate-500 mb-3 flex items-center justify-between">
          <span>{numbers.length} numéro{numbers.length > 1 ? "s" : ""} reconnu{numbers.length > 1 ? "s" : ""}</span>
          {numbers.length > 0 && <button onClick={async () => setInfo((await copyNumbers()) ? "Numéros copiés." : "Copie impossible.")} className="flex items-center gap-1 font-semibold text-emerald-700"><Copy size={12} /> Copier</button>}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Message</label>
        <textarea value={message} onChange={(e) => setMessage(e.target.value)} rows={5} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-1" placeholder="Votre message…" />
        <div className="text-xs text-slate-400 mb-3">{message.length} caractères</div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Photo (optionnel)</label>
        <div className="flex items-center gap-3 mb-3">
          <label className="text-xs font-semibold text-slate-600 border border-slate-200 rounded-lg px-3 py-1.5 flex items-center gap-1 cursor-pointer">
            <ImageIcon size={14} /> {photo ? "Changer la photo" : "Ajouter une photo"}
            <input type="file" accept="image/*" onChange={pickPhoto} className="hidden" />
          </label>
          {preview && <img src={preview} alt="" className="h-12 w-12 object-cover rounded-lg border border-slate-200" />}
          {photo && <button onClick={() => { setPhoto(null); setPreview(""); }} className="text-slate-400"><X size={16} /></button>}
        </div>

        {info && <div className="text-xs text-amber-700 bg-amber-50 rounded-lg px-2.5 py-1.5 mb-3">{info}</div>}

        <div className="flex gap-2">
          {photo ? (
            <button onClick={sendWithPhoto} disabled={!numbers.length && !message} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm disabled:opacity-40">Envoyer avec la photo</button>
          ) : (
            <a href={numbers.length ? href : undefined} onClick={(e) => { if (!numbers.length) e.preventDefault(); }} className={"flex-1 text-center py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm " + (numbers.length ? "" : "opacity-40")}>Ouvrir dans Messages</a>
          )}
        </div>
        {photo && <p className="text-xs text-slate-400 mt-2">Avec une photo, le téléphone ouvre le menu de partage : choisissez Messages. Un SMS classique ne peut pas contenir de photo par lien.</p>}
      </div>
    </div>
  );
}

function CommCalendar({ commActions, view, setView, anchor, setAnchor, onEdit, oswald }) {
  const todayISO = isoDate(new Date());
  const items = {};
  commActions.forEach((a) => {
    (a.channels || []).forEach((c) => {
      if (!c.date) return;
      (items[c.date] = items[c.date] || []).push({ a, c });
    });
  });
  let days;
  let title;
  if (view === "week") {
    const ws = mondayOf(anchor);
    days = Array.from({ length: 7 }, (_, i) => addDays(ws, i));
    title = "Semaine du " + fmtShort(ws) + " au " + fmtShort(addDays(ws, 6));
  } else {
    const first = new Date(anchor.getFullYear(), anchor.getMonth(), 1);
    const start = mondayOf(first);
    const last = new Date(anchor.getFullYear(), anchor.getMonth() + 1, 0);
    const n = Math.ceil((((last - start) / 86400000) + 1) / 7) * 7;
    days = Array.from({ length: n }, (_, i) => addDays(start, i));
    const nm = first.toLocaleDateString("fr-FR", { month: "long", year: "numeric" });
    title = nm.charAt(0).toUpperCase() + nm.slice(1);
  }
  function shift(dir) {
    if (view === "week") setAnchor(addDays(anchor, 7 * dir));
    else setAnchor(new Date(anchor.getFullYear(), anchor.getMonth() + dir, 1));
  }
  const chipFor = ({ a, c }, i) => {
    const t = COMM_TYPES.find((x) => x.key === c.key) || COMM_TYPES[5];
    return (
      <button
        key={a.id + c.key + i}
        onClick={() => onEdit(a)}
        title={a.eventLabel + " — " + t.label}
        className={"w-full text-left rounded px-1 py-0.5 mb-0.5 leading-tight truncate " + t.bg + " " + t.text + (c.done ? " line-through opacity-50" : "")}
        style={{ fontSize: "11px" }}
      >
        {a.eventLabel} · {t.label}{c.key === "autre" && c.label ? " (" + c.label + ")" : ""}
      </button>
    );
  };
  return (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-3 mb-4">
      <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
        <div className="flex items-center gap-1">
          <button onClick={() => shift(-1)} className="p-1 rounded bg-slate-50 border border-slate-200 text-slate-600"><ChevronLeft size={16} /></button>
          <div className="font-bold text-emerald-900 text-sm px-2" style={oswald}>{title}</div>
          <button onClick={() => shift(1)} className="p-1 rounded bg-slate-50 border border-slate-200 text-slate-600"><ChevronRight size={16} /></button>
          <button onClick={() => setAnchor(new Date())} className="text-xs text-amber-600 font-semibold ml-1">Aujourd'hui</button>
        </div>
        <div className="flex rounded-lg border border-slate-200 overflow-hidden">
          {[["week", "Semaine"], ["month", "Mois"]].map(([k, l]) => (
            <button key={k} onClick={() => setView(k)} className={"text-xs font-bold px-3 py-1 " + (view === k ? "bg-emerald-600 text-white" : "bg-white text-slate-500")}>{l}</button>
          ))}
        </div>
      </div>
      <div className="overflow-x-auto">
        <div style={{ minWidth: "640px" }}>
          <div className="grid grid-cols-7 gap-1 mb-1">
            {DAY_SHORT.map((d) => <div key={d} className="text-center text-xs font-bold text-slate-400">{d}</div>)}
          </div>
          <div className="grid grid-cols-7 gap-1">
            {days.map((d) => {
              const iso = isoDate(d);
              const list = items[iso] || [];
              const inMonth = view === "week" || d.getMonth() === anchor.getMonth();
              const max = view === "week" ? 20 : 3;
              return (
                <div key={iso} className={"rounded-lg border p-1 " + (iso === todayISO ? "border-amber-300 bg-amber-50" : "border-slate-100 bg-slate-50") + (inMonth ? "" : " opacity-40")} style={{ minHeight: view === "week" ? "96px" : "70px" }}>
                  <div className={"text-xs font-bold mb-0.5 " + (iso === todayISO ? "text-amber-600" : "text-slate-400")}>{d.getDate()}</div>
                  {list.slice(0, max).map(chipFor)}
                  {list.length > max && <div className="text-xs text-slate-400">+{list.length - max}</div>}
                </div>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}

function CommRulesForm({ rules, saveRules, eventGroups, allNames, onDone }) {
  const typeKeys = ["anniversaire", "reservation", "tournoi_fft", "tournoi_loisirs", ...eventGroups.map((g) => g.name)];
  const [lead, setLead] = useState(rules.lead ?? 15);
  const [types, setTypes] = useState(() => JSON.parse(JSON.stringify(rules.types || {})));
  const get = (k) => types[k] || { assignee: "Tout le monde", channels: [] };
  const setT = (k, patch) => setTypes((t) => ({ ...t, [k]: { ...get(k), ...patch } }));
  function toggleChan(k, ck) {
    const r = get(k);
    const has = r.channels.some((c) => c.key === ck);
    setT(k, { channels: has ? r.channels.filter((c) => c.key !== ck) : [...r.channels, { key: ck, daysBefore: 7 }] });
  }
  function setDays(k, ck, v) {
    const r = get(k);
    setT(k, { channels: r.channels.map((c) => (c.key === ck ? { ...c, daysBefore: Math.max(0, Number(v) || 0) } : c)) });
  }
  async function submit() {
    await saveRules({ lead: Math.max(0, Number(lead) || 0), types });
    onDone();
  }
  return (
    <div>
        <p className="text-xs text-slate-400 mb-3">Pour chaque type d'évènement : les canaux, combien de jours avant l'évènement, et le responsable. L'action de communication est créée automatiquement quelques jours avant la première publication.</p>
        <div className="flex items-center gap-2 mb-4 bg-amber-50 rounded-lg px-3 py-2">
          <span className="text-sm text-slate-700">Créer l'action</span>
          <input type="number" min="0" value={lead} onChange={(e) => setLead(e.target.value)} className="w-16 border border-slate-200 rounded-lg px-2 py-1 text-sm" />
          <span className="text-sm text-slate-700">jours avant la date de la première action</span>
        </div>
        <div className="space-y-3 mb-4">
          {typeKeys.map((k) => {
            const r = get(k);
            return (
              <div key={k} className="border border-slate-200 rounded-xl p-3">
                <div className="flex items-center justify-between gap-2 mb-2">
                  <div className="font-bold text-slate-700 text-sm">{commTypeKeyLabel(k)}</div>
                  <select value={r.assignee || "Tout le monde"} onChange={(e) => setT(k, { assignee: e.target.value })} className="border border-slate-200 rounded-lg px-2 py-1 text-xs">
                    <option value="Tout le monde">Responsable : tout le monde</option>
                    {allNames.map((n) => <option key={n} value={n}>Responsable : {n}</option>)}
                  </select>
                </div>
                <div className="flex flex-wrap gap-1.5 mb-1">
                  {COMM_TYPES.filter((t) => t.key !== "autre").map((t) => (
                    <button key={t.key} onClick={() => toggleChan(k, t.key)} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (r.channels.some((c) => c.key === t.key) ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>{t.label}</button>
                  ))}
                </div>
                {r.channels.map((c) => {
                  const t = COMM_TYPES.find((x) => x.key === c.key);
                  return (
                    <div key={c.key} className="flex items-center gap-2 mt-1.5 text-sm text-slate-600">
                      <span className={"text-xs font-bold rounded px-1.5 py-0.5 " + t.bg + " " + t.text} style={{ minWidth: "7rem" }}>{t.label}</span>
                      <input type="number" min="0" value={c.daysBefore} onChange={(e) => setDays(k, c.key, e.target.value)} className="w-16 border border-slate-200 rounded-lg px-2 py-1 text-sm" />
                      <span className="text-xs">jours avant l'évènement</span>
                    </div>
                  );
                })}
              </div>
            );
          })}
        </div>
        <button onClick={submit} className="w-full py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
    </div>
  );
}

function CommRulesModal({ rules, saveRules, eventGroups, allNames, oswald, onClose }) {
  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "620px", maxHeight: "90vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-1">
          <div className="font-bold text-emerald-900 flex items-center gap-1.5" style={oswald}><Settings2 size={16} /> Réglage communication</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        <CommRulesForm rules={rules} saveRules={saveRules} eventGroups={eventGroups} allNames={allNames} onDone={onClose} />
      </div>
    </div>
  );
}

function CommRow({ action, status, archived, onToggleChannel, onArchive, onDelete, onEdit, employees }) {
  const fullyDone = commIsFullyDone(action);
  const todayISO = isoDate(new Date());
  const tomorrowISO = isoDate(addDays(new Date(), 1));
  const statusStyle = {
    done: "bg-emerald-100 border-emerald-400",
    late: "bg-rose-100 border-rose-500",
    soon: "bg-orange-100 border-orange-500",
    neutral: "bg-white border-slate-200",
  }[status];

  function channelStatus(c) {
    if (c.done) return "done";
    if (!c.date) return "neutral";
    if (c.date < todayISO) return "late";
    if (c.date === todayISO || c.date === tomorrowISO) return "soon";
    return "neutral";
  }

  return (
    <div className={"rounded-lg border-2 px-3 py-2 " + statusStyle}>
      <div className="flex items-start justify-between gap-2">
        <button
          onClick={onArchive}
          title={archived ? "Remettre dans les actions" : "Archiver cette action"}
          className="mt-0.5 shrink-0 flex items-center gap-1 text-xs font-semibold rounded-md border border-slate-300 bg-white text-slate-600 px-1.5 py-0.5"
        >
          <Archive size={12} /> {archived ? "Désarchiver" : "Archiver"}
        </button>
        <div className="min-w-0 flex-1">
          <div className="text-base font-bold text-slate-800 truncate">
            {action.eventLabel}
            <span> · {fmtDateFR(action.eventDate)}</span>
          </div>
          <div className="flex flex-wrap gap-1 mt-1">
            {(action.channels || []).map((c) => {
              const type = COMM_TYPES.find((t) => t.key === c.key) || COMM_TYPES[0];
              const label = c.key === "autre" ? c.label || "Autre" : type.label;
              const cStatus = channelStatus(c);
              const chipStyle = {
                done: "bg-emerald-600 text-white border-emerald-600",
                late: "bg-rose-500 text-white border-rose-500",
                soon: "bg-orange-500 text-white border-orange-500",
                neutral: type.bg + " " + type.text + " border-transparent",
              }[cStatus];
              return (
                <button
                  key={c.key}
                  onClick={() => onToggleChannel(c.key)}
                  className={"flex items-center gap-1 text-xs font-semibold rounded-full px-2 py-0.5 border " + chipStyle}
                >
                  {c.done && <Check size={11} />}
                  <span className={c.done ? "line-through" : ""}>{label} {fmtDateFR(c.date)}</span>
                </button>
              );
            })}
          </div>
          {action.comment && <div className="text-xs text-slate-500 mt-1">{action.comment}</div>}
        </div>
        {action.assignee && <div className="shrink-0"><PersonPill name={action.assignee} employees={employees} dim={fullyDone} big /></div>}
        <button onClick={onEdit} title="Modifier" className="text-slate-400 shrink-0"><Pencil size={14} /></button>
        <button onClick={onDelete} title="Supprimer" className="text-slate-400 hover:text-rose-600 shrink-0"><Trash2 size={14} /></button>
      </div>
    </div>
  );
}

function CommModal({ modal, onClose, onSave, onDelete, eventEntries, allNames, commDisabledTypes, oswald }) {
  const todayISO = isoDate(new Date());
  const monthAheadISO = isoDate(addDays(new Date(), 30));
  const disabled = commDisabledTypes || [];
  const availableEvents = eventEntries
    .filter((e) => ((e.date >= todayISO && e.date <= monthAheadISO) || e.id === modal.eventId) && !disabled.includes(commTypeKeyForEvent(e)))
    .sort((a, b) => a.date.localeCompare(b.date));

  const [source, setSource] = useState(modal.eventId ? "event" : modal.mode === "edit" ? "other" : "event");
  const [eventId, setEventId] = useState(modal.eventId || "");
  const [customLabel, setCustomLabel] = useState(modal.eventId ? "" : modal.eventLabel || "");
  const [customDate, setCustomDate] = useState(modal.eventId ? todayISO : modal.eventDate || todayISO);
  const [channels, setChannels] = useState(modal.channels || []);
  const [assignee, setAssignee] = useState(modal.assignee || "Tout le monde");
  const [comment, setComment] = useState(modal.comment || "");
  const [error, setError] = useState("");

  function toggleChannel(key) {
    setChannels((prev) => {
      const exists = prev.find((c) => c.key === key);
      if (exists) return prev.filter((c) => c.key !== key);
      return [...prev, { key, label: "", date: todayISO, done: false }];
    });
  }
  function updateChannel(key, patch) {
    setChannels((prev) => prev.map((c) => (c.key === key ? { ...c, ...patch } : c)));
  }

  function submit() {
    if (source === "other") {
      if (!customLabel.trim()) { setError("Décrivez la communication."); return; }
    } else if (!eventId) {
      setError("Sélectionnez un évènement.");
      return;
    }
    if (channels.length === 0) { setError("Sélectionnez au moins un canal de communication."); return; }
    if (channels.some((c) => c.key === "autre" && !c.label.trim())) { setError("Précisez le canal \"Autre\"."); return; }

    if (source === "other") {
      onSave({ eventId: "", eventDate: customDate, eventLabel: customLabel.trim(), channels, assignee, comment });
    } else {
      const ev = eventEntries.find((e) => e.id === eventId);
      onSave({ eventId, eventDate: ev ? ev.date : modal.eventDate, eventLabel: ev ? summarizeEntry(ev) : modal.eventLabel, channels, assignee, comment });
    }
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "440px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.mode === "add" ? "Nouvelle communication" : "Modifier la communication"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Basé sur</label>
        <div className="grid grid-cols-2 gap-1.5 mb-3">
          <button onClick={() => setSource("event")} className={"py-2 rounded-lg text-xs font-bold border " + (source === "event" ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
            Évènement existant
          </button>
          <button onClick={() => setSource("other")} className={"py-2 rounded-lg text-xs font-bold border " + (source === "other" ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
            Autre
          </button>
        </div>

        {source === "event" ? (
          <div className="mb-3">
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Évènement (prochain mois)</label>
            <select value={eventId} onChange={(e) => setEventId(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm">
              <option value="">Sélectionner un évènement</option>
              {availableEvents.map((e) => (
                <option key={e.id} value={e.id}>{fmtDateFR(e.date)} — {summarizeEntry(e)}</option>
              ))}
            </select>
            {availableEvents.length === 0 && <div className="text-xs text-slate-400 mt-1">Aucun évènement disponible dans le mois à venir.</div>}
          </div>
        ) : (
          <div className="grid grid-cols-2 gap-3 mb-3">
            <div className="col-span-2">
              <label className="text-xs font-semibold text-slate-500 mb-1 block">Description</label>
              <input value={customLabel} onChange={(e) => setCustomLabel(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" placeholder="Ex: Promotion rentrée" />
            </div>
            <div className="col-span-2">
              <label className="text-xs font-semibold text-slate-500 mb-1 block">Date de référence</label>
              <input type="date" value={customDate} onChange={(e) => setCustomDate(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
            </div>
          </div>
        )}

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Canaux de communication</label>
        <div className="flex flex-wrap gap-1.5 mb-3">
          {COMM_TYPES.map((t) => (
            <button
              key={t.key}
              onClick={() => toggleChannel(t.key)}
              className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (channels.some((c) => c.key === t.key) ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}
            >
              {t.label}
            </button>
          ))}
        </div>

        {channels.length > 0 && (
          <div className="space-y-2 mb-3">
            {channels.map((c) => {
              const type = COMM_TYPES.find((t) => t.key === c.key);
              return (
                <div key={c.key} className="border border-slate-200 rounded-lg p-2">
                  <div className="flex items-center justify-between gap-2 mb-1.5">
                    <span className={"text-xs font-bold rounded px-1.5 py-0.5 " + type.bg + " " + type.text}>{type.label}</span>
                    <label className="flex items-center gap-1.5 text-xs text-slate-600">
                      <input type="checkbox" checked={c.done} onChange={(e) => updateChannel(c.key, { done: e.target.checked })} /> Fait
                    </label>
                  </div>
                  {c.key === "autre" && (
                    <input
                      value={c.label}
                      onChange={(e) => updateChannel(c.key, { label: e.target.value })}
                      placeholder="Précisez le canal"
                      className="w-full border border-slate-200 rounded px-2 py-1.5 text-sm mb-1.5"
                    />
                  )}
                  <input type="date" value={c.date} onChange={(e) => updateChannel(c.key, { date: e.target.value })} className="w-full border border-slate-200 rounded px-2 py-1.5 text-sm" />
                </div>
              );
            })}
          </div>
        )}

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Assigné à</label>
        <div className="flex flex-wrap gap-1.5 mb-3">
          <button onClick={() => setAssignee("Tout le monde")} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (assignee === "Tout le monde" ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
            Tout le monde
          </button>
          {allNames.map((n) => (
            <button key={n} onClick={() => setAssignee(n)} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (assignee === n ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
              {n}
            </button>
          ))}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire (optionnel)</label>
        <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- PLANNING ---------------- */




function fmtHoursLabel(h) {
  const whole = Math.floor(h + 1e-9);
  const mins = Math.round((h - whole) * 60);
  return mins === 0 ? whole + "h" : whole + "h" + String(mins).padStart(2, "0");
}

function MarkerModal({ info, onClose, onSave, onDelete, oswald }) {
  const [type, setType] = useState(info.type);
  const [hours, setHours] = useState(info.hours ?? 7);
  const opts = [];
  for (let h = 0.5; h <= 14; h += 0.5) opts.push(h);
  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "380px" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div>
            <div className="text-xs text-slate-400 uppercase tracking-wide">{fmtDateFR(info.date)}</div>
            <div className="font-bold text-emerald-900" style={oswald}>{info.employee}</div>
          </div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        <div className="grid grid-cols-2 gap-2 mb-4">
          <button onClick={() => setType("cp")} className={"py-2 rounded-lg text-sm font-bold border " + (type === "cp" ? "bg-slate-600 text-white border-slate-600" : "border-slate-200 text-slate-500")}>Congé payé</button>
          <button onClick={() => setType("cours")} className={"py-2 rounded-lg text-sm font-bold border " + (type === "cours" ? "bg-sky-600 text-white border-sky-600" : "border-slate-200 text-slate-500")}>Cours</button>
        </div>
        <label className="text-xs font-semibold text-slate-500 mb-1 block">Heures déduites du total à faire</label>
        <div className="flex gap-2 mb-1">
          <select value={hours} onChange={(e) => setHours(Number(e.target.value))} className="flex-1 border border-slate-200 rounded-lg px-2 py-2 text-sm">
            {opts.map((h) => <option key={h} value={h}>{fmtHoursLabel(h)}</option>)}
          </select>
          <button onClick={() => setHours(7)} className="px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-600">Journée (7h)</button>
        </div>
        <p className="text-xs text-slate-400 mb-4">Par défaut, la journée entière : 7h en moins sur le temps de travail de la semaine.</p>
        <div className="flex gap-2">
          {info.exists && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold"><Trash2 size={16} /> Retirer</button>
          )}
          <button onClick={() => onSave(type, hours)} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

function PlanningTab({ profile, isManager: isManagerRole, oswald, employees, markers, saveMarkers, eventEntries, actions, commActions }) {
  const [editMode, setEditMode] = useState(false);
  const todayStart = () => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; };
  const [fromDate, setFromDate] = useState(todayStart);
  const [weeksShown, setWeeksShown] = useState(3);
  const [pickerOpen, setPickerOpen] = useState(false);
  const sentinel = useRef(null);
  const isToday = sameDay(fromDate, new Date());
  const firstMonday = mondayOf(fromDate);
  const weeks = Array.from({ length: weeksShown }, (_, i) => addDays(firstMonday, 7 * i));

  useEffect(() => {
    const el = sentinel.current;
    if (!el || typeof IntersectionObserver === "undefined") return;
    const io = new IntersectionObserver((entries) => {
      if (entries.some((e) => e.isIntersecting)) setWeeksShown((n) => Math.min(n + 2, 60));
    }, { rootMargin: "400px" });
    io.observe(el);
    return () => io.disconnect();
  }, [weeksShown]);

  function shiftFrom(days) {
    setFromDate((d) => addDays(d, days));
    setWeeksShown(3);
  }

  return (
    <div>
      <div className="sticky pb-2 pt-1" style={{ top: "var(--hdr)", zIndex: 30, background: "#f1f5f9" }}>
      <div className="flex items-center justify-between mb-3">
        <button onClick={() => shiftFrom(-7)} title="Semaine précédente" className="p-2 rounded-lg bg-white shadow-sm border border-slate-200 text-slate-600">
          <ChevronLeft size={18} />
        </button>
        <div className="text-center relative">
          <button onClick={() => setPickerOpen((o) => !o)} className="font-bold text-emerald-900" style={{ ...oswald, textDecoration: "underline", textDecorationStyle: "dotted" }}>
            {isToday ? "À partir d'aujourd'hui" : "À partir du " + fmtDateFR(isoDate(fromDate))}
          </button>
          <div>
            {isToday ? (
              <span className="text-xs text-slate-400">Jours passés masqués · touchez la date pour voir l'historique</span>
            ) : (
              <button onClick={() => { setFromDate(todayStart()); setWeeksShown(3); }} className="text-xs text-amber-600 font-semibold">Revenir à aujourd'hui</button>
            )}
          </div>
          {pickerOpen && (
            <>
              <div className="fixed inset-0 z-40" onClick={() => setPickerOpen(false)} />
              <div className="absolute mt-2 z-50 bg-white rounded-lg shadow-lg border border-slate-200 p-3" style={{ left: "50%", transform: "translateX(-50%)" }}>
                <div className="text-xs text-slate-400 mb-1 whitespace-nowrap">Afficher les jours à partir du :</div>
                <input
                  type="date"
                  autoFocus
                  onChange={(e) => {
                    if (e.target.value) {
                      setFromDate(new Date(e.target.value + "T00:00:00"));
                      setWeeksShown(3);
                      setPickerOpen(false);
                    }
                  }}
                  className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm"
                />
              </div>
            </>
          )}
        </div>
        <button onClick={() => shiftFrom(7)} title="Semaine suivante" className="p-2 rounded-lg bg-white shadow-sm border border-slate-200 text-slate-600">
          <ChevronRight size={18} />
        </button>
      </div>

      {isManagerRole && (
        <div className="flex items-center justify-between gap-3 mb-3">
          <p className="text-xs text-slate-400 hidden sm:block">
            {editMode ? "Cliquez une ligne pour ajouter (créneau, CP ou cours). Sur ordinateur : glissez sur une ligne pour créer, glissez un créneau pour le déplacer, tirez ses bords pour l'agrandir. Le « + » à côté d'une date ajoute un extra." : "Planning en lecture seule. Cliquez sur « Modifier » pour changer le planning."}
          </p>
          <button
            onClick={() => setEditMode((m) => !m)}
            className={"shrink-0 ml-auto flex items-center gap-1.5 text-sm font-bold rounded-lg px-3 py-1.5 border " + (editMode ? "bg-emerald-600 text-white border-emerald-600" : "bg-white text-emerald-700 border-emerald-300")}
          >
            {editMode ? <><Check size={15} /> Terminer</> : <><Pencil size={15} /> Modifier</>}
          </button>
        </div>
      )}
      </div>

      {weeks.map((w) => (
        <WeekBlock key={isoDate(w)} weekStart={w} fromDate={fromDate} editMode={editMode} profile={profile} isManager={isManagerRole} oswald={oswald} employees={employees} markers={markers} saveMarkers={saveMarkers} eventEntries={eventEntries} actions={actions} commActions={commActions} />
      ))}
      <div ref={sentinel} className="py-4 text-center">
        <button onClick={() => setWeeksShown((n) => Math.min(n + 2, 60))} className="text-xs font-semibold text-slate-400 border border-slate-200 rounded-lg px-3 py-1.5 bg-white">Afficher 2 semaines de plus</button>
      </div>
    </div>
  );
}

function WeekBlock({ weekStart, fromDate, editMode, profile, isManager: isManagerRole, oswald, employees, markers, saveMarkers, eventEntries, actions, commActions }) {
  const [markerModal, setMarkerModal] = useState(null);
  const isManager = isManagerRole && editMode;
  const [slots, setSlots] = useState([]);
  const [events, setEvents] = useState({});
  const [loading, setLoading] = useState(true);
  const [modal, setModal] = useState(null);
  const [viewSlot, setViewSlot] = useState(null);

  const weekKey = isoDate(weekStart);

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    (async () => {
      let s = await storageGet("planning:" + weekKey, null);
      if (s === null) {
        s = PLANNING_SEED[weekKey] || [];
        await storageSet("planning:" + weekKey, s);
      }
      let e = await storageGet("events:" + weekKey, null);
      if (e === null) {
        e = EVENTS_SEED[weekKey] || {};
        await storageSet("events:" + weekKey, e);
      }
      if (!cancelled) {
        setSlots(s);
        setEvents(e);
        setLoading(false);
      }
    })();
    return () => { cancelled = true; };
  }, [weekKey]);

  const saveSlots = useCallback(async (next) => {
    setSlots(next);
    await storageSet("planning:" + weekKey, next);
  }, [weekKey]);

  const saveEvents = useCallback(async (next) => {
    setEvents(next);
    await storageSet("events:" + weekKey, next);
  }, [weekKey]);

  function openAddModal(dayIndex, employee, x, width) {
    const ratio = Math.min(1, Math.max(0, x / width));
    let startMin = RANGE_START + ratio * RANGE_TOTAL;
    startMin = Math.round(startMin / 30) * 30;
    startMin = Math.min(startMin, RANGE_END - 60);
    const endMin = Math.min(startMin + 120, RANGE_END);
    setModal({ mode: "add", id: null, day: dayIndex, employee, start: startMin, end: endMin, comment: "" });
  }
  function openAddExtra(dayIndex) {
    setModal({ mode: "add", id: null, day: dayIndex, employee: "", extra: true, start: 17 * 60, end: 23 * 60, comment: "" });
  }
  function openRangeModal(dayIndex, employee, start, end) {
    setModal({ mode: "add", id: null, day: dayIndex, employee, start, end, comment: "" });
  }
  async function handleMoveSlot(id, start, end) {
    await saveSlots(slots.map((x) => (x.id === id ? { ...x, start, end } : x)));
  }
  function dueCount(name) {
    const t = isoDate(new Date());
    const a = (actions || []).filter((x) => !x.done && x.date && x.date <= t && (x.assignees || []).includes(name)).length;
    const c = (commActions || []).filter((x) => x.assignee === name && (x.channels || []).some((ch) => !ch.done && ch.date && ch.date <= t)).length;
    return a + c;
  }
  function openEditModal(slot) {
    if (isManager) setModal({ mode: "edit", ...slot });
    else setViewSlot(slot);
  }
  async function handleSaveSlot(data) {
    if (data.end <= data.start) return;
    let next;
    if (modal.mode === "add") {
      const id = Date.now() + "-" + Math.random().toString(36).slice(2, 8);
      next = [...slots, { id, day: modal.day, employee: data.employee || modal.employee, start: data.start, end: data.end, comment: data.comment, ...(modal.extra ? { extra: true } : {}) }];
    } else {
      next = slots.map((s) => (s.id === modal.id ? { ...s, start: data.start, end: data.end, comment: data.comment } : s));
    }
    await saveSlots(next);
    setModal(null);
  }
  async function handleDeleteSlot() {
    await saveSlots(slots.filter((s) => s.id !== modal.id));
    setModal(null);
  }
  async function handleEventChange(dayIndex, text) {
    await saveEvents({ ...events, [dayIndex]: text });
  }

  function markerObj(dateISO, employee) {
    return markers.find((mk) => mk.date === dateISO && mk.employee === employee) || null;
  }
  async function saveMarker(dateISO, employee, type, hours) {
    const idx = markers.findIndex((mk) => mk.date === dateISO && mk.employee === employee);
    let next;
    if (type === null) {
      next = markers.filter((_, i) => i !== idx);
    } else if (idx >= 0) {
      next = markers.map((mk, i) => (i === idx ? { ...mk, type, hours } : mk));
    } else {
      next = [...markers, { id: "mk-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6), date: dateISO, employee, type, hours }];
    }
    await saveMarkers(next);
    setMarkerModal(null);
  }
  const weekMarkers = markers.filter((mk) => mk.date >= isoDate(weekStart) && mk.date <= isoDate(addDays(weekStart, 6)));

  const weekEnd = addDays(weekStart, 6);

  return (
    <div className="mb-6">
      <div className="text-xs font-bold text-slate-400 uppercase tracking-wide mb-2">Semaine du {fmtShort(weekStart)} au {fmtShort(weekEnd)}</div>

      {loading ? (
        <div className="text-center text-slate-400 py-10">Chargement du planning…</div>
      ) : (
        <div className="plan-layout"><div style={{ minWidth: 0 }}>{Array.from({ length: 7 }, (_, i) => i).filter((i) => addDays(weekStart, i) >= fromDate).map((dayIndex) => { const date = addDays(weekStart, dayIndex); return (
          <DayCard
            key={dayIndex}
            date={date}
            dayIndex={dayIndex}
            slots={slots.filter((s) => s.day === dayIndex)}
            isManager={isManager}
            onAddSlot={openAddModal}
            onEditSlot={openEditModal}
            currentEmployeeName={profile.role === "employe" && !profile.generic ? profile.name : null}
            oswald={oswald}
            eventText={events[dayIndex] || ""}
            onEventChange={(text) => handleEventChange(dayIndex, text)}
            employees={employees}
            markerObj={(employee) => markerObj(isoDate(date), employee)}
            onOpenMarker={(employee, type) => { const m = markerObj(isoDate(date), employee); setMarkerModal({ date: isoDate(date), employee, type: (m && m.type) || type || "cp", hours: m ? (m.hours ?? 7) : 7, exists: !!m }); }}
            onMoveSlot={handleMoveSlot}
            onQuickMarker={(employee, type) => { const m = markerObj(isoDate(date), employee); const same = m && m.type === type; saveMarker(isoDate(date), employee, same ? null : type, same ? 0 : (m ? (m.hours ?? 7) : 7)); }}
            onAddRange={openRangeModal}
            dueCount={dueCount}
            dayEvents={eventEntries.filter((e) => e.date === isoDate(date))}
            onAddExtra={isManager ? openAddExtra : null}
          />
        ); })}
        </div>
        <div className="plan-side" style={{ minWidth: 0 }}>
          <div className="text-xs font-bold text-slate-400 uppercase tracking-wide mb-2 mt-1 lg:mt-0">Récap — présence par heure</div>
          <RecapView weekStart={weekStart} slots={slots} oswald={oswald} />
          <WeeklyTotals slots={slots} oswald={oswald} employees={employees} markers={weekMarkers} />
        </div>
        </div>
      )}

      {modal && <SlotModal modal={modal} onClose={() => setModal(null)} onSave={handleSaveSlot} onDelete={handleDeleteSlot} oswald={oswald} employees={employees} onPickMarker={(type) => { const m = modal; setModal(null); setMarkerModal({ date: isoDate(addDays(weekStart, m.day)), employee: m.employee, type, hours: 7, exists: false }); }} />}
      {markerModal && <MarkerModal info={markerModal} onClose={() => setMarkerModal(null)} onSave={(type, hours) => saveMarker(markerModal.date, markerModal.employee, type, hours)} onDelete={() => saveMarker(markerModal.date, markerModal.employee, null, 0)} oswald={oswald} />}
      {viewSlot && <SlotViewModal slot={viewSlot} onClose={() => setViewSlot(null)} oswald={oswald} employees={employees} />}
    </div>
  );
}

function DayCard({ date, dayIndex, slots, isManager, onAddSlot, onEditSlot, currentEmployeeName, oswald, eventText, onEventChange, employees, markerObj, onOpenMarker, onMoveSlot, onAddRange, onQuickMarker, dueCount, dayEvents, onAddExtra }) {
  const today = sameDay(date, new Date());
  const [editingEvent, setEditingEvent] = useState(false);
  const [draft, setDraft] = useState(eventText);

  const [drag, setDrag] = useState(null);
  const dragRef = useRef(null);
  const suppress = useRef(false);
  const clampN = (v, a, b) => Math.max(a, Math.min(b, v));

  function beginDrag(e, rect, compute, finish) {
    const x0 = e.clientX;
    let moved = false;
    const mv = (ev) => {
      const dx = ev.clientX - x0;
      if (!moved && Math.abs(dx) < 4) return;
      moved = true;
      const dm = Math.round(((dx / rect.width) * RANGE_TOTAL) / 30) * 30;
      const r = compute(dm);
      dragRef.current = r;
      setDrag(r);
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
      const r = dragRef.current;
      dragRef.current = null;
      setDrag(null);
      if (moved && r) {
        suppress.current = true;
        setTimeout(() => { suppress.current = false; }, 0);
        finish(r);
      }
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  }
  function slotPointerDown(e, slot, mode) {
    if (!isManager || e.pointerType !== "mouse" || e.button !== 0) return;
    e.stopPropagation();
    const rect = e.currentTarget.closest("[data-bar]").getBoundingClientRect();
    const dur = slot.end - slot.start;
    beginDrag(e, rect, (dm) => {
      if (mode === "move") {
        const st = clampN(slot.start + dm, RANGE_START, Math.max(RANGE_START, Math.min(RANGE_END - 30, RANGE_MAX - dur)));
        return { id: slot.id, start: st, end: st + dur };
      }
      if (mode === "l") return { id: slot.id, start: clampN(slot.start + dm, RANGE_START, slot.end - 30), end: slot.end };
      return { id: slot.id, start: slot.start, end: clampN(slot.end + dm, slot.start + 30, slot.end > RANGE_END ? RANGE_MAX : RANGE_END) };
    }, (r) => onMoveSlot(slot.id, r.start, r.end));
  }
  function barPointerDown(e, emp) {
    if (!isManager || e.pointerType !== "mouse" || e.button !== 0 || e.target.closest("[data-slot],[data-badge]")) return;
    const rect = e.currentTarget.getBoundingClientRect();
    const anchor = clampN(Math.round((RANGE_START + ((e.clientX - rect.left) / rect.width) * RANGE_TOTAL) / 30) * 30, RANGE_START, RANGE_END);
    beginDrag(e, rect, (dm) => {
      let a = anchor, b = clampN(anchor + dm, RANGE_START, RANGE_END);
      if (b < a) [a, b] = [b, a];
      if (b - a < 30) {
        b = Math.min(RANGE_END, a + 30);
        a = b - 30;
      }
      return { id: "new", emp, start: a, end: b };
    }, (r) => onAddRange(dayIndex, emp, r.start, r.end));
  }

  function handleBarClick(e, employee) {
    if (!isManager) return;
    if (suppress.current) return;
    const rect = e.currentTarget.getBoundingClientRect();
    const x = e.clientX - rect.left;
    onAddSlot(dayIndex, employee, x, rect.width);
  }

  function commitEvent() {
    setEditingEvent(false);
    if (draft !== eventText) onEventChange(draft);
  }

  return (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 mb-2.5 overflow-hidden">
      <div className={"px-3 py-1.5 border-b flex items-center justify-between " + (today ? "bg-amber-50 border-amber-100" : "bg-emerald-50 border-emerald-100")}>
        <div className="flex items-center gap-2">
          <div className="font-bold text-emerald-900 text-sm" style={oswald}>{fmtDayLabel(date)}</div>
          {onAddExtra && (
            <button onClick={() => onAddExtra(dayIndex)} title="Ajouter un extra" className="w-5 h-5 rounded-full bg-emerald-600 text-white flex items-center justify-center">
              <Plus size={13} />
            </button>
          )}
        </div>
        {today && <span className="text-xs font-bold text-amber-600 uppercase">Aujourd'hui</span>}
      </div>

      <div className="flex">
        <div className="overflow-x-auto flex-1">
          <div className="day-tl">
            <div className="relative h-4 ml-24 mr-2 mt-1.5">
              {HOURS.map((h) => (
                <div key={h} className="absolute text-slate-400 text-xs" style={{ left: pct(h * 60 - RANGE_START) + "%" }}>{h}h</div>
              ))}
            </div>
            <div className="px-2 pb-2">
              {[...employees, ...[...new Set(slots.map((s) => s.employee))].filter((n) => !employees.some((e) => e.name === n)).map((n) => ({ name: n, extra: true }))].map((empObj) => {
                const emp = empObj.name;
                const empSlots = slots.filter((s) => s.employee === emp);
                const isMe = currentEmployeeName === emp;
                const colors = empObj.extra ? EXTRA_COLORS : empColor(emp, employees);
                const mo = markerObj(emp);
                const marker = mo ? mo.type : null;
                const mh = mo ? (mo.hours ?? 7) : 7;
                return (
                  <div key={emp} className="flex items-center mb-1">
                    <div className={"w-24 shrink-0 text-xs font-semibold pr-2 flex items-center gap-1 " + (isMe ? "text-amber-600" : empObj.extra ? "text-pink-600" : "text-slate-600")}>
                      <span className="truncate flex-1 min-w-0">{emp}</span>
                      {isManager && !empObj.extra && (
                        <button
                          onClick={(e) => { e.stopPropagation(); onQuickMarker(emp, "cours"); }}
                          title="Cours (journée)"
                          className={"shrink-0 w-5 h-5 rounded text-xs font-bold leading-none " + (marker === "cours" ? "bg-sky-600 text-white" : "bg-slate-100 text-slate-400")}
                        >
                          C
                        </button>
                      )}
                      {today && !empObj.extra && dueCount && dueCount(emp) > 0 && (
                        <span title="Actions à faire aujourd'hui ou en retard" className="shrink-0 min-w-4 h-4 px-1 rounded-full bg-rose-500 text-white flex items-center justify-center" style={{ fontSize: "10px", lineHeight: 1 }}>{dueCount(emp)}</span>
                      )}
                    </div>
                    <div data-bar="1" className="relative flex-1 h-6 bg-slate-50 rounded-md border border-slate-100" style={{ cursor: isManager ? "pointer" : "default" }} onPointerDown={(e) => barPointerDown(e, emp)} onClick={(e) => handleBarClick(e, emp)}>
                      {HOURS.map((h) => (
                        <div key={h} className="absolute top-0 bottom-0 border-l border-slate-100 pointer-events-none" style={{ left: pct(h * 60 - RANGE_START) + "%" }} />
                      ))}
                      {marker === "cp" && (
                        <div className={"absolute inset-0 rounded-md flex items-center justify-center pointer-events-none " + (mh >= 7 ? "bg-slate-300" : "")} style={mh < 7 ? { background: "repeating-linear-gradient(45deg, rgba(100,116,139,0.18), rgba(100,116,139,0.18) 6px, transparent 6px, transparent 12px)" } : undefined}>
                          <span data-badge="1" onClick={(e) => { e.stopPropagation(); if (isManager) onOpenMarker(emp); }} className={"bg-slate-200 text-slate-600 text-xs font-bold px-1 rounded " + (isManager ? "pointer-events-auto cursor-pointer" : "")}>CP{mh < 7 ? " " + fmtHoursLabel(mh) : ""}</span>
                        </div>
                      )}
                      {marker === "cours" && (
                        <div
                          className="absolute inset-0 rounded-md flex items-center px-1.5 pointer-events-none"
                          style={{ background: "repeating-linear-gradient(45deg, rgba(2,132,199,0.12), rgba(2,132,199,0.12) 6px, transparent 6px, transparent 12px)" }}
                        >
                          <span data-badge="1" onClick={(e) => { e.stopPropagation(); if (isManager) onOpenMarker(emp); }} className={"bg-sky-100 text-sky-700 text-xs font-bold px-1 rounded " + (isManager ? "pointer-events-auto cursor-pointer" : "")}>Cours{mh < 7 ? " " + fmtHoursLabel(mh) : ""}</span>
                        </div>
                      )}
                      {drag && drag.id === "new" && drag.emp === emp && (
                        <div className={"absolute top-0.5 bottom-0.5 rounded opacity-60 pointer-events-none " + colors.bg} style={{ left: pct(drag.start - RANGE_START) + "%", width: pct(drag.end - drag.start) + "%" }} />
                      )}
                      {empSlots.map((slot) => {
                        const d = drag && drag.id === slot.id ? drag : slot;
                        return (
                          <div
                            key={slot.id}
                            data-slot="1"
                            onPointerDown={(e) => slotPointerDown(e, slot, "move")}
                            onClick={(e) => { e.stopPropagation(); if (suppress.current) return; onEditSlot(slot); }}
                            className={"absolute top-0.5 bottom-0.5 rounded flex items-center px-1.5 text-white text-xs font-semibold overflow-hidden select-none " + colors.bg + (drag && drag.id === slot.id ? " ring-2 ring-amber-400 z-10" : "")}
                            style={{ left: pct(d.start - RANGE_START) + "%", width: pct(Math.min(d.end, RANGE_END) - d.start) + "%", cursor: isManager ? "grab" : "pointer" }}
                          >
                            {isManager && <span onPointerDown={(e) => slotPointerDown(e, slot, "l")} className="absolute left-0 top-0 bottom-0 w-1.5 bg-black/20" style={{ cursor: "ew-resize" }} />}
                            <span className="truncate">{fmtTime(d.start)}–{fmtTime(d.end)}{d.end > 24 * 60 ? " (+1)" : ""}</span>
                            {slot.comment && <MessageSquare size={11} className="ml-1 shrink-0" />}
                            {isManager && <span onPointerDown={(e) => slotPointerDown(e, slot, "r")} className="absolute right-0 top-0 bottom-0 w-1.5 bg-black/20" style={{ cursor: "ew-resize" }} />}
                          </div>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        <div className="day-evt shrink-0 border-l border-slate-100 px-2 py-1.5 bg-slate-50">
          <div className="text-xs font-bold text-slate-400 uppercase tracking-wide mb-1">Événement</div>
          {dayEvents && dayEvents.length > 0 && (
            <div className="space-y-1 mb-1.5">
              {dayEvents.map((e) => (
                <div key={e.id} className={"text-xs rounded px-1.5 py-1 " + (e.kind === "anniversaire" ? "bg-violet-100 text-violet-700" : e.kind === "reservation" ? "bg-sky-100 text-sky-700" : e.kind === "tournoi" ? "bg-orange-100 text-orange-700" : "bg-amber-100 text-amber-700")}>
                  {summarizeEntry(e)}
                </div>
              ))}
            </div>
          )}
          {editingEvent ? (
            <textarea
              autoFocus
              value={draft}
              onChange={(e) => setDraft(e.target.value)}
              onBlur={commitEvent}
              rows={4}
              className="w-full text-xs border border-slate-200 rounded p-1"
            />
          ) : (
            <div
              onClick={() => isManager && setEditingEvent(true)}
              className={"text-xs text-slate-600 min-h-8 whitespace-pre-line " + (isManager ? "cursor-pointer" : "")}
            >
              {eventText || (isManager ? <span className="text-slate-300">Toucher pour ajouter</span> : <span className="text-slate-300">—</span>)}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function RecapView({ weekStart, slots, oswald }) {
  function countAt(dayIndex, hour) {
    const point = hour * 60;
    return slots.filter((s) => s.day === dayIndex && s.start <= point && s.end > point).length;
  }
  function shade(n) {
    if (n === 0) return "bg-slate-50 text-slate-300";
    if (n === 1) return "bg-emerald-50 text-emerald-700";
    if (n === 2) return "bg-emerald-200 text-emerald-800";
    if (n === 3) return "bg-emerald-400 text-emerald-950";
    return "bg-emerald-600 text-white";
  }
  const days = Array.from({ length: 7 }, (_, i) => addDays(weekStart, i));

  return (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-2">
      <div className="flex mb-1">
        <div className="w-9 shrink-0" />
        {days.map((date, dayIndex) => (
          <div key={dayIndex} className="flex-1 text-center text-xs font-bold text-emerald-900 leading-tight" style={oswald}>
            {DAY_SHORT[dayIndex]}
            <div className="font-normal text-slate-400">{date.getDate()}</div>
          </div>
        ))}
      </div>
      {HOURS.map((h) => (
        <div key={h} className="flex items-center mb-0.5">
          <div className="w-9 shrink-0 text-xs text-slate-400">{h}h</div>
          {days.map((_, dayIndex) => {
            const n = countAt(dayIndex, h);
            return (
              <div key={dayIndex} className={"flex-1 mx-0.5 h-6 rounded flex items-center justify-center text-xs font-bold " + shade(n)}>
                {n > 0 ? n : ""}
              </div>
            );
          })}
        </div>
      ))}
      <div className="px-1 pt-1.5 text-xs text-slate-400">Nombre d'employés présents par heure.</div>
    </div>
  );
}

function WeeklyTotals({ slots, oswald, employees, markers }) {
  const extraNames = [...new Set(slots.map((s) => s.employee))].filter((n) => !employees.some((e) => e.name === n));
  const rows = [...employees.map((e) => ({ ...e })), ...extraNames.map((n) => ({ name: n, extra: true }))].map((empObj) => {
    const emp = empObj.name;
    const hours = slots.filter((s) => s.employee === emp).reduce((sum, s) => sum + (s.end - s.start), 0) / 60;
    const off = empObj.extra ? 0 : (markers || []).filter((m) => m.employee === emp).reduce((sum, m) => sum + (m.hours ?? 7), 0);
    const base = empObj.extra ? null : empObj.weeklyHours ?? 35;
    const target = base === null ? null : Math.max(0, base - off);
    return { emp, hours, target, off, extra: !!empObj.extra };
  }).filter((t) => t.hours > 0 || (t.target !== null && t.target > 0));

  if (rows.length === 0) return null;

  return (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-3 mt-3">
      <div className="text-xs font-bold text-slate-400 uppercase tracking-wide mb-2">Heures de la semaine (faites / théoriques)</div>
      <div className="flex flex-wrap gap-2">
        {rows.map(({ emp, hours, target, off, extra }) => {
          const colors = extra ? EXTRA_COLORS : empColor(emp, employees);
          const diff = target === null ? 0 : hours - target;
          const box = target === null || Math.abs(diff) < 0.01 ? "bg-slate-50 border-slate-100" : diff < 0 ? "bg-yellow-50 border-yellow-200" : "bg-red-50 border-red-200";
          return (
            <div key={emp} title={off > 0 ? "Dont " + fmtHoursLabel(off) + " de CP / cours déduites" : ""} className={"flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border " + box}>
              <span className={"w-2.5 h-2.5 rounded-full " + colors.bg} />
              <span className="text-sm font-semibold text-slate-700">{emp}</span>
              <span className="text-sm font-bold text-slate-900" style={oswald}>{fmtHoursLabel(hours)}{target !== null ? "/" + fmtHoursLabel(target) : ""}</span>
              {target !== null && Math.abs(diff) >= 0.01 && (
                <span className={"text-xs font-semibold " + (diff < 0 ? "text-yellow-700" : "text-red-600")}>{diff < 0 ? "−" : "+"}{fmtHoursLabel(Math.abs(diff))}</span>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function SlotModal({ modal, onClose, onSave, onDelete, oswald, employees, onPickMarker }) {
  const [start, setStart] = useState(modal.start);
  const [end, setEnd] = useState(modal.end);
  const [comment, setComment] = useState(modal.comment || "");
  const [error, setError] = useState("");
  const [name, setName] = useState(modal.employee || "");
  const timeOptions = [];
  for (let m = RANGE_START; m <= RANGE_MAX; m += 30) timeOptions.push(m);
  const colors = modal.extra ? EXTRA_COLORS : empColor(modal.employee, employees);

  function submit() {
    if (modal.extra && !name.trim()) { setError("Indiquez le nom de l'extra."); return; }
    if (end <= start) { setError("L'heure de fin doit être après l'heure de début."); return; }
    onSave({ start, end, comment, employee: name.trim() });
  }

  function applyPreset(p) {
    if (modal.mode === "add") {
      if (modal.extra && !name.trim()) { setError("Indiquez le nom de l'extra."); return; }
      onSave({ start: p.start, end: p.end, comment, employee: name.trim() });
      return;
    }
    setStart(p.start);
    setEnd(p.end);
    setError("");
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "420px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div>
            <div className="text-xs text-slate-400 uppercase tracking-wide">{DAY_NAMES[modal.day]}</div>
            {modal.extra ? (
              <input autoFocus value={name} onChange={(e) => { setName(e.target.value); setError(""); }} placeholder="Nom de l'extra" className="border border-pink-300 rounded-lg px-2 py-1 text-sm font-bold text-pink-700 mt-0.5" />
            ) : (
              <div className={"font-bold " + colors.text} style={oswald}>{modal.employee}</div>
            )}
          </div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        {modal.mode === "add" && !modal.extra && onPickMarker && (
          <div className="grid grid-cols-2 gap-2 mb-3">
            <button onClick={() => onPickMarker("cp")} className="py-2 rounded-lg text-sm font-bold bg-slate-100 text-slate-600">Congé payé (CP)</button>
            <button onClick={() => onPickMarker("cours")} className="py-2 rounded-lg text-sm font-bold bg-sky-50 text-sky-700">Cours</button>
          </div>
        )}
        {modal.mode === "add" && (
          <div className="mb-3">
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire (optionnel — visible par tous)</label>
            <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} placeholder="Ex: remplace Nathan, ouverture..." className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
          </div>
        )}

        <div className="grid grid-cols-2 gap-2 mb-4">
          {PRESETS.map((p) => (
            <button key={p.key} onClick={() => applyPreset(p)} className="text-left px-3 py-2 rounded-lg border border-slate-200 hover:bg-slate-50">
              <div className="text-sm font-semibold text-slate-700">{p.label}</div>
              <div className="text-xs text-slate-400">{fmtTime(p.start)} – {fmtTime(p.end)}</div>
            </button>
          ))}
        </div>
        {modal.mode === "add" && <div className="text-xs text-slate-400 -mt-2 mb-4">Un créneau pré-rempli s'enregistre directement, sans passer par "Enregistrer".</div>}
        {error && modal.extra && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="grid grid-cols-2 gap-3 mb-3">
          <div>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Début</label>
            <select value={start} onChange={(e) => { setStart(Number(e.target.value)); setError(""); }} className="w-full border border-slate-200 rounded-lg px-2 py-2 text-sm">
              {timeOptions.map((m) => <option key={m} value={m}>{fmtTime(m)}{m >= 24 * 60 ? " (lendemain)" : ""}</option>)}
            </select>
          </div>
          <div>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Fin</label>
            <select value={end} onChange={(e) => { setEnd(Number(e.target.value)); setError(""); }} className="w-full border border-slate-200 rounded-lg px-2 py-2 text-sm">
              {timeOptions.map((m) => <option key={m} value={m}>{fmtTime(m)}{m >= 24 * 60 ? " (lendemain)" : ""}</option>)}
            </select>
          </div>
        </div>

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        {modal.mode === "edit" && (
          <div className="mb-4">
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire (visible par tous)</label>
            <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} placeholder="Ex: remplace Nathan, ouverture..." className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
          </div>
        )}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

function SlotViewModal({ slot, onClose, oswald, employees }) {
  const colors = empColor(slot.employee, employees);
  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "380px" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-3">
          <div className={"font-bold " + colors.text} style={oswald}>{slot.employee}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        <div className="text-slate-700 font-semibold mb-2">{fmtTime(slot.start)} – {fmtTime(slot.end)}</div>
        {slot.comment ? (
          <div className="bg-slate-50 rounded-lg p-3 text-sm text-slate-600">{slot.comment}</div>
        ) : (
          <div className="text-sm text-slate-400">Aucun commentaire.</div>
        )}
      </div>
    </div>
  );
}

/* ---------------- ÉVÉNEMENT (JOURNALIER) ---------------- */

function kindStyle(kind) {
  if (kind === "anniversaire") return "bg-violet-50 text-violet-700";
  if (kind === "reservation") return "bg-sky-50 text-sky-700";
  if (kind === "tournoi") return "bg-orange-50 text-orange-700";
  return "bg-amber-50 text-amber-700";
}
function dotColor(kind) {
  if (kind === "anniversaire") return "bg-violet-500";
  if (kind === "reservation") return "bg-sky-500";
  if (kind === "tournoi") return "bg-orange-500";
  return "bg-amber-500";
}
function startOfMonth(d) {
  return new Date(d.getFullYear(), d.getMonth(), 1);
}
function endOfMonth(d) {
  return new Date(d.getFullYear(), d.getMonth() + 1, 0);
}

function EvenementTab({ employees, profile, actions, saveActions, eventEntries, saveEventEntries, eventGroups, oswald }) {
  const [monthStart, setMonthStart] = useState(startOfMonth(new Date()));
  const [evView, setEvView] = useState("month");
  const [evWeek, setEvWeek] = useState(mondayOf(new Date()));
  const [selectedDate, setSelectedDate] = useState(new Date());
  const [modal, setModal] = useState(null);
  const [search, setSearch] = useState("");
  const [upcomingFilter, setUpcomingFilter] = useState("all");

  function changeMonth(delta) {
    if (evView === "week") {
      setEvWeek((w) => addDays(w, 7 * delta));
      return;
    }
    setMonthStart((m) => {
      const d = new Date(m);
      d.setMonth(d.getMonth() + delta);
      return d;
    });
  }
  function goToday() {
    const t = new Date();
    setMonthStart(startOfMonth(t));
    setEvWeek(mondayOf(t));
    setSelectedDate(t);
  }

  async function handleSave(data) {
    let next;
    let createdEntry = null;
    if (modal.mode === "add") {
      const id = "evt-" + Date.now();
      createdEntry = { id, date: modal.date, createdBy: profile.name, createdTs: Date.now(), ...data };
      next = [...eventEntries, createdEntry];
    } else {
      next = eventEntries.map((e) => (e.id === modal.id ? { ...e, ...data } : e));
    }
    await saveEventEntries(next);

    if (createdEntry && createdEntry.kind === "tournoi") {
      const label =
        createdEntry.subtype === "fft"
          ? "Tournoi FFT " + (createdEntry.level || "")
          : createdEntry.loisirsType === "Autres"
          ? createdEntry.comment || "Tournoi loisirs"
          : createdEntry.loisirsType || "Tournoi loisirs";
      const dueDate = isoDate(addDays(new Date(createdEntry.date + "T00:00:00"), -15));
      const newAction = {
        id: "act-" + Date.now() + "-comm",
        text: "Faire communication " + label,
        date: dueDate,
        assignees: ["Ewan"],
        priority: "moyenne",
        comment: "Évènement le " + new Date(createdEntry.date + "T00:00:00").toLocaleDateString("fr-FR", { day: "numeric", month: "long", year: "numeric" }),
        freq: "",
        done: false,
        doneBy: null,
        doneTs: null,
        createdBy: profile.name,
        createdTs: Date.now(),
      };
      await saveActions([...actions, newAction]);
    }

    setModal(null);
  }
  async function handleDelete() {
    await saveEventEntries(eventEntries.filter((e) => e.id !== modal.id));
    setModal(null);
  }

  const gridStart = mondayOf(startOfMonth(monthStart));
  const gridEndAnchor = endOfMonth(monthStart);
  const lastRowStart = mondayOf(gridEndAnchor);
  const gridEnd = addDays(lastRowStart, 6);

  const gridDays = [];
  if (evView === "week") {
    for (let k = 0; k < 7; k++) gridDays.push(addDays(evWeek, k));
  } else {
    let cursor = new Date(gridStart);
    while (cursor <= gridEnd) {
      gridDays.push(new Date(cursor));
      cursor = addDays(cursor, 1);
    }
  }

  const allWeeks = [];
  for (let i = 0; i < gridDays.length; i += 7) {
    allWeeks.push(gridDays.slice(i, i + 7));
  }
  const todayISO = isoDate(new Date());

  const selectedISO = isoDate(selectedDate);
  const dayEntries = eventEntries.filter((e) => e.date === selectedISO);
  const monthLabel = evView === "week" ? "Semaine du " + fmtShort(evWeek) + " au " + fmtShort(addDays(evWeek, 6)) : monthStart.toLocaleDateString("fr-FR", { month: "long", year: "numeric" });

  const searchResults = search.trim()
    ? eventEntries
        .filter((e) => summarizeEntry(e).toLowerCase().includes(search.trim().toLowerCase()))
        .sort((a, b) => b.date.localeCompare(a.date))
    : null;

  return (
    <div>
      <div className="relative mb-3">
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Rechercher un évènement..."
          className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm"
        />
      </div>

      {searchResults ? (
        <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100">
          {searchResults.length === 0 ? (
            <div className="text-center text-slate-400 py-6 text-sm">Aucun résultat.</div>
          ) : (
            searchResults.map((e) => (
              <button
                key={e.id}
                onClick={() => setModal({ mode: "edit", ...e })}
                className="w-full text-left px-3 py-2.5 hover:bg-slate-50"
              >
                <div className="text-xs text-slate-400 mb-0.5 capitalize">{fmtDayLabel(new Date(e.date + "T00:00:00"))}</div>
                <div className="text-sm font-semibold text-slate-700">{summarizeEntry(e)}</div>
              </button>
            ))
          )}
        </div>
      ) : (
        <>
      <div className="evt-layout">
      <div className="evt-cal" style={{ minWidth: 0 }}>
      <div className="flex items-center justify-between mb-3">
        <button onClick={() => changeMonth(-1)} className="p-2 rounded-lg bg-white shadow-sm border border-slate-200 text-slate-600">
          <ChevronLeft size={18} />
        </button>
        <div className="text-center">
          <div className="font-bold text-emerald-900 capitalize" style={oswald}>{monthLabel}</div>
          <button onClick={goToday} className="text-xs text-amber-600 font-semibold">Aujourd'hui</button>
        </div>
        <button onClick={() => changeMonth(1)} className="p-2 rounded-lg bg-white shadow-sm border border-slate-200 text-slate-600">
          <ChevronRight size={18} />
        </button>
      </div>

      <div className="flex justify-center mb-3">
        <div className="flex rounded-lg border border-slate-200 overflow-hidden">
          {[["week", "Semaine"], ["month", "Mois"]].map(([k, l]) => (
            <button key={k} onClick={() => { setEvView(k); if (k === "week") setEvWeek(mondayOf(selectedDate)); else setMonthStart(startOfMonth(selectedDate)); }} className={"text-xs font-bold px-4 py-1 " + (evView === k ? "bg-emerald-600 text-white" : "bg-white text-slate-500")}>{l}</button>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-7 gap-1 mb-1">
        {DAY_SHORT.map((d) => (
          <div key={d} className="text-center text-xs font-bold text-slate-400">{d}</div>
        ))}
      </div>

      <div className="grid grid-cols-7 gap-1 mb-4">
        {gridDays.map((date, i) => {
          const dISO = isoDate(date);
          const inMonth = evView === "week" || date.getMonth() === monthStart.getMonth();
          const entries = eventEntries.filter((e) => e.date === dISO);
          const isSelected = dISO === selectedISO;
          const isToday = sameDay(date, new Date());
          return (
            <button
              key={i}
              onClick={() => setSelectedDate(date)}
              style={evView === "week" ? { minHeight: "170px" } : undefined}
              className={
                "cal-cell rounded-lg border p-1 flex flex-col items-start w-full text-left " +
                (isSelected ? "bg-emerald-600 border-emerald-600" : isToday ? "bg-amber-50 border-amber-200" : "bg-white border-slate-100") +
                (inMonth ? "" : " opacity-40")
              }
            >
              <div className="flex w-full items-start justify-between">
                <span className={"text-xs font-bold " + (isSelected ? "text-white" : "text-slate-700")}>{date.getDate()}</span>
                <span
                  role="button"
                  title="Ajouter un évènement"
                  onClick={(ev) => { ev.stopPropagation(); setSelectedDate(date); setModal({ mode: "add", id: null, date: dISO, kind: null }); }}
                  className="cal-plus items-center justify-center rounded-full bg-emerald-600 text-white"
                  style={{ width: "18px", height: "18px", border: isSelected ? "1px solid #fff" : "none" }}
                >
                  <Plus size={12} />
                </span>
              </div>
              <div className="cal-chips gap-0.5 mt-1 w-full">
                {entries.slice(0, evView === "week" ? 12 : 4).map((e) => (
                  <span
                    key={e.id}
                    onClick={(ev) => { ev.stopPropagation(); setModal({ mode: "edit", ...e }); }}
                    className={"cal-chip rounded w-full " + kindStyle(e.kind)}
                    title={summarizeEntry(e)}
                  >
                    {summarizeEntry(e)}
                  </span>
                ))}
                {entries.length > (evView === "week" ? 12 : 4) && <span className={"text-xs " + (isSelected ? "text-white" : "text-slate-400")}>+{entries.length - 4} autres</span>}
              </div>
              <div className="cal-dots flex-wrap gap-0.5 mt-auto">
                {entries.slice(0, 4).map((e) => (
                  <span key={e.id} className={"w-1.5 h-1.5 rounded-full " + dotColor(e.kind)} />
                ))}
              </div>
            </button>
          );
        })}
      </div>

      </div>
      <div className="evt-side" style={{ minWidth: 0 }}>
      <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
        <div className="px-3 py-2 bg-emerald-50 border-b border-emerald-100 font-bold text-emerald-900 text-sm" style={oswald}>
          {fmtDayLabel(selectedDate)}
        </div>
        <div className="p-3">
          {dayEntries.length === 0 ? (
            <div className="text-xs text-slate-400 mb-2">Aucun évènement.</div>
          ) : (
            <div className="space-y-1.5 mb-2">
              {dayEntries.map((e) => (
                <button
                  key={e.id}
                  onClick={() => setModal({ mode: "edit", ...e })}
                  className={"w-full text-left px-2.5 py-2 rounded-lg text-xs font-semibold " + kindStyle(e.kind)}
                >
                  {summarizeEntry(e)}
                </button>
              ))}
            </div>
          )}
          <button
            onClick={() => setModal({ mode: "add", id: null, date: selectedISO, kind: null })}
            className="text-xs font-semibold text-emerald-700 border border-dashed border-emerald-300 rounded-lg px-3 py-1.5 flex items-center gap-1"
          >
            <Plus size={14} /> Ajouter un évènement
          </button>
        </div>
      </div>

      <div className="mt-5">
        <div className="flex items-center justify-between mb-2">
          <div className="text-xs font-bold text-slate-400 uppercase tracking-wide">À venir</div>
          <select value={upcomingFilter} onChange={(e) => setUpcomingFilter(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1 text-xs">
            <option value="all">Tous les types</option>
            <option value="anniversaire">Anniversaire</option>
            <option value="reservation">Réservation</option>
            <option value="tournoi_fft">Tournoi FFT</option>
            <option value="tournoi_loisirs">Tournoi loisirs</option>
            {eventGroups.map((g) => (
              <option key={g.id} value={g.name}>{g.name}</option>
            ))}
          </select>
        </div>
        {(() => {
          function matchesFilter(e) {
            if (upcomingFilter === "all") return true;
            if (upcomingFilter === "anniversaire") return e.kind === "anniversaire";
            if (upcomingFilter === "reservation") return e.kind === "reservation";
            if (upcomingFilter === "tournoi_fft") return e.kind === "tournoi" && e.subtype === "fft";
            if (upcomingFilter === "tournoi_loisirs") return e.kind === "tournoi" && e.subtype === "loisirs";
            return e.kind === "simple" && e.category === upcomingFilter;
          }
          const upcoming = eventEntries.filter((e) => e.date >= todayISO && matchesFilter(e)).sort((a, b) => a.date.localeCompare(b.date));
          if (upcoming.length === 0) {
            return <div className="text-center text-slate-400 py-6 text-sm">Aucun évènement à venir.</div>;
          }
          const byWeek = [];
          upcoming.forEach((e) => {
            const wk = isoDate(mondayOf(new Date(e.date + "T00:00:00")));
            let group = byWeek[byWeek.length - 1];
            if (!group || group.week !== wk) {
              group = { week: wk, items: [] };
              byWeek.push(group);
            }
            group.items.push(e);
          });
          return byWeek.map((group) => {
            const weekStartDate = new Date(group.week + "T00:00:00");
            const weekEndDate = addDays(weekStartDate, 6);
            return (
              <div key={group.week} className="bg-white rounded-xl border border-slate-200 mb-3 overflow-hidden">
                <div className="px-3 py-2 bg-slate-50 border-b border-slate-100 font-bold text-slate-700 text-sm">
                  Semaine du {fmtShort(weekStartDate)} au {fmtShort(weekEndDate)}
                </div>
                <div className="divide-y divide-slate-100">
                  {group.items.map((e) => {
                    const d = new Date(e.date + "T00:00:00");
                    const dayLabel = DAY_SHORT[(d.getDay() + 6) % 7] + " " + String(d.getDate()).padStart(2, "0");
                    return (
                      <button
                        key={e.id}
                        onClick={() => setModal({ mode: "edit", ...e })}
                        className="w-full text-left px-3 py-2 flex items-start gap-2 hover:bg-slate-50"
                      >
                        <span className="text-xs font-bold text-slate-400 w-14 shrink-0">{dayLabel}</span>
                        <span className="text-xs font-semibold text-slate-700 flex-1">{summarizeEntry(e)}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            );
          });
        })()}
      </div>
      </div>
      </div>

        </>
      )}

      {modal && <EventModal modal={modal} eventGroups={eventGroups} onClose={() => setModal(null)} onSave={handleSave} onDelete={handleDelete} oswald={oswald} eventEntries={eventEntries} />}
    </div>
  );
}

function EventModal({ modal, eventGroups, onClose, onSave, onDelete, oswald, eventEntries }) {

  const [kind, setKind] = useState(modal.kind || null);

  const [slot, setSlot] = useState(modal.slot || "13h30");
  const [firstName, setFirstName] = useState(modal.firstName || "");
  const [lastName, setLastName] = useState(modal.lastName || "");
  const [age, setAge] = useState(modal.age || "");
  const [sportDuration, setSportDuration] = useState(modal.sportDuration || "1h");
  const [childCount, setChildCount] = useState(modal.childCount || "");
  const [phone, setPhone] = useState(modal.phone || "");
  const [email, setEmail] = useState(modal.email || "");
  const [depositPaid, setDepositPaid] = useState(modal.depositPaid || false);
  const [invitesSent, setInvitesSent] = useState(modal.invitesSent || false);
  const [fieldsBlocked, setFieldsBlocked] = useState(modal.fieldsBlocked || false);

  const [forWhom, setForWhom] = useState(modal.forWhom || "");
  const [isBar, setIsBar] = useState(modal.isBar || false);
  const [isSport, setIsSport] = useState(modal.isSport || false);
  const [time, setTime] = useState(modal.time || "");
  const [description, setDescription] = useState(modal.description || "");
  const [confirmed, setConfirmed] = useState(modal.confirmed || false);

  const [subtype, setSubtype] = useState(modal.subtype || null);
  const [level, setLevel] = useState(modal.level || FFT_LEVELS[0]);
  const [loisirsType, setLoisirsType] = useState(modal.loisirsType || LOISIRS_TYPES[0]);

  const [category, setCategory] = useState(modal.category || eventGroups[0]?.name || "");
  const [comment, setComment] = useState(modal.comment || "");

  const [error, setError] = useState("");

  const takenSlots = eventEntries
    .filter((e) => e.kind === "anniversaire" && e.date === modal.date && e.id !== modal.id)
    .map((e) => e.slot);

  function submit() {
    if (kind === "anniversaire") {
      if (!firstName.trim()) { setError("Le prénom est requis."); return; }
      if (takenSlots.includes(slot)) { setError("Ce créneau est déjà réservé pour un autre anniversaire ce jour-là."); return; }
      onSave({ kind, slot, firstName: firstName.trim(), lastName: lastName.trim(), age, sportDuration, childCount, phone, email, depositPaid, invitesSent, fieldsBlocked });
    } else if (kind === "reservation") {
      if (!forWhom.trim()) { setError("Merci de préciser pour qui est la réservation."); return; }
      onSave({ kind, forWhom: forWhom.trim(), isBar, isSport, time, description, confirmed });
    } else if (kind === "tournoi") {
      if (subtype === "fft") {
        onSave({ kind, subtype, level, comment: comment.trim() });
      } else {
        if (loisirsType === "Autres" && !comment.trim()) { setError("Merci de préciser le type de tournoi."); return; }
        onSave({ kind, subtype, loisirsType, comment: loisirsType === "Autres" ? comment.trim() : "" });
      }
    } else {
      if (!comment.trim()) { setError("Merci d'ajouter un commentaire."); return; }
      onSave({ kind: "simple", category, comment: comment.trim() });
    }
  }

  if (modal.mode === "add" && !kind) {
    return (
      <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
        <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "380px" }} onClick={(e) => e.stopPropagation()}>
          <div className="flex items-center justify-between mb-4">
            <div className="font-bold text-emerald-900" style={oswald}>Type d'évènement</div>
            <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
          </div>
          <div className="grid grid-cols-2 gap-2">
            <button onClick={() => setKind("anniversaire")} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
              Anniversaire
            </button>
            <button onClick={() => setKind("reservation")} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
              Réservation
            </button>
            <button onClick={() => setKind("tournoi")} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
              Tournoi
            </button>
            {eventGroups.map((g) => (
              <button key={g.id} onClick={() => { setKind("simple"); setCategory(g.name); }} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
                {g.name}
              </button>
            ))}
          </div>
        </div>
      </div>
    );
  }

  if (modal.mode === "add" && kind === "tournoi" && !subtype) {
    return (
      <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
        <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "380px" }} onClick={(e) => e.stopPropagation()}>
          <div className="flex items-center justify-between mb-4">
            <div className="font-bold text-emerald-900" style={oswald}>Type de tournoi</div>
            <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
          </div>
          <div className="grid grid-cols-1 gap-2">
            <button onClick={() => setSubtype("fft")} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
              Tournoi FFT
            </button>
            <button onClick={() => setSubtype("loisirs")} className="py-3 rounded-lg border border-slate-200 text-sm font-semibold text-slate-700 hover:bg-slate-50">
              Tournoi loisirs
            </button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "420px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>
            {kind === "anniversaire" ? "Anniversaire" : kind === "reservation" ? "Réservation" : kind === "tournoi" ? (subtype === "fft" ? "Tournoi FFT" : "Tournoi loisirs") : category || "Évènement"}
          </div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        {kind === "anniversaire" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Créneau</label>
            <div className="grid grid-cols-3 gap-1.5 mb-3">
              {ANNIV_SLOTS.map((s) => {
                const taken = takenSlots.includes(s);
                return (
                  <button
                    key={s}
                    onClick={() => !taken && setSlot(s)}
                    disabled={taken}
                    className={
                      "py-2 rounded-lg text-xs font-bold border " +
                      (taken ? "border-slate-100 text-slate-300 bg-slate-50 line-through cursor-not-allowed" : slot === s ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")
                    }
                  >
                    {s}
                  </button>
                );
              })}
            </div>
            <div className="grid grid-cols-2 gap-3 mb-3">
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Prénom</label>
                <input value={firstName} onChange={(e) => setFirstName(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Nom</label>
                <input value={lastName} onChange={(e) => setLastName(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
            </div>
            <div className="grid grid-cols-2 gap-3 mb-3">
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Âge</label>
                <input type="number" value={age} onChange={(e) => setAge(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Nombre d'enfants</label>
                <input type="number" value={childCount} onChange={(e) => setChildCount(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
            </div>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Durée du sport</label>
            <div className="grid grid-cols-2 gap-1.5 mb-3">
              {ANNIV_DURATIONS.map((d) => (
                <button key={d} onClick={() => setSportDuration(d)} className={"py-2 rounded-lg text-xs font-bold border " + (sportDuration === d ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
                  {d}
                </button>
              ))}
            </div>
            <div className="grid grid-cols-2 gap-3 mb-3">
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Téléphone</label>
                <input value={phone} onChange={(e) => setPhone(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
              <div>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Email</label>
                <input value={email} onChange={(e) => setEmail(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
              </div>
            </div>
            <div className="space-y-2 mb-3">
              <label className="flex items-center gap-2 text-sm text-slate-700">
                <input type="checkbox" checked={depositPaid} onChange={(e) => setDepositPaid(e.target.checked)} /> Acompte payé
              </label>
              <label className="flex items-center gap-2 text-sm text-slate-700">
                <input type="checkbox" checked={invitesSent} onChange={(e) => setInvitesSent(e.target.checked)} /> Cartons envoyés
              </label>
              <label className="flex items-center gap-2 text-sm text-slate-700">
                <input type="checkbox" checked={fieldsBlocked} onChange={(e) => setFieldsBlocked(e.target.checked)} /> Terrains bloqués
              </label>
            </div>
          </>
        )}

        {kind === "reservation" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Pour qui</label>
            <input value={forWhom} onChange={(e) => setForWhom(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Entreprise XX" />
            <div className="flex gap-4 mb-3">
              <label className="flex items-center gap-2 text-sm text-slate-700">
                <input type="checkbox" checked={isBar} onChange={(e) => setIsBar(e.target.checked)} /> Bar
              </label>
              <label className="flex items-center gap-2 text-sm text-slate-700">
                <input type="checkbox" checked={isSport} onChange={(e) => setIsSport(e.target.checked)} /> Sport
              </label>
            </div>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Heure (pour le récap, optionnel)</label>
            <input value={time} onChange={(e) => setTime(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: 18h" />
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Description (nombre de personnes, horaire...)</label>
            <textarea value={description} onChange={(e) => setDescription(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />
            <label className="flex items-center gap-2 text-sm text-slate-700 mb-3">
              <input type="checkbox" checked={confirmed} onChange={(e) => setConfirmed(e.target.checked)} /> Confirmé
            </label>
          </>
        )}

        {kind === "tournoi" && subtype === "fft" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Niveau Tournoi FFT</label>
            <div className="grid grid-cols-3 gap-1.5 mb-3">
              {FFT_LEVELS.map((l) => (
                <button key={l} onClick={() => setLevel(l)} className={"py-2 rounded-lg text-xs font-bold border " + (level === l ? "bg-orange-500 text-white border-orange-500" : "border-slate-200 text-slate-500")}>
                  {l}
                </button>
              ))}
            </div>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire (optionnel)</label>
            <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />
          </>
        )}

        {kind === "tournoi" && subtype === "loisirs" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Type de tournoi loisirs</label>
            <div className="grid grid-cols-1 gap-1.5 mb-3">
              {LOISIRS_TYPES.map((t) => (
                <button key={t} onClick={() => setLoisirsType(t)} className={"py-2 rounded-lg text-xs font-bold border text-left px-3 " + (loisirsType === t ? "bg-orange-500 text-white border-orange-500" : "border-slate-200 text-slate-500")}>
                  {t}
                </button>
              ))}
            </div>
            {loisirsType === "Autres" && (
              <>
                <label className="text-xs font-semibold text-slate-500 mb-1 block">Précisez</label>
                <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />
              </>
            )}
          </>
        )}

        {kind === "simple" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Groupe</label>
            <select value={category} onChange={(e) => setCategory(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3">
              {eventGroups.map((g) => <option key={g.id} value={g.name}>{g.name}</option>)}
            </select>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire</label>
            <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={3} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />
          </>
        )}

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- CHECKLISTS (OUVERTURE / FERMETURE) ---------------- */


function ChecklistTab({ type, title, seed, isManager, profile, oswald }) {
  const [tasks, setTasks] = useState([]);
  const [done, setDone] = useState({});
  const [finished, setFinished] = useState(null);
  const [loading, setLoading] = useState(true);
  const [manageOpen, setManageOpen] = useState(false);
  const [taskModal, setTaskModal] = useState(null);
  const [valueModal, setValueModal] = useState(null);

  const todayISO = isoDate(new Date());
  const doneKey = `checklist:${type}:${todayISO}`;
  const finishedKey = `process-done:${type}:${todayISO}`;

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    (async () => {
      let t = await storageGet(`tasks:${type}:v4`, null);
      if (t === null) {
        t = seed;
        await storageSet(`tasks:${type}:v4`, t);
      }
      const d = await storageGet(doneKey, {});
      const f = await storageGet(finishedKey, null);
      if (!cancelled) {
        setTasks(t);
        setDone(d);
        setFinished(f);
        setLoading(false);
      }
    })();
    return () => { cancelled = true; };
  }, [type, doneKey, finishedKey]);

  async function toggleTask(task) {
    if (done[task.id]) {
      const next = { ...done };
      delete next[task.id];
      setDone(next);
      await storageSet(doneKey, next);
      return;
    }
    if (task.valueLabel) {
      setValueModal({ taskId: task.id, label: task.valueLabel });
      return;
    }
    const next = { ...done, [task.id]: { by: profile.name, ts: Date.now() } };
    setDone(next);
    await storageSet(doneKey, next);
  }

  async function confirmValue(value) {
    const next = { ...done, [valueModal.taskId]: { by: profile.name, ts: Date.now(), value } };
    setDone(next);
    await storageSet(doneKey, next);
    setValueModal(null);
  }

  async function finishProcess() {
    const entry = { by: profile.name, ts: Date.now() };
    setFinished(entry);
    await storageSet(finishedKey, entry);
  }

  async function saveTask(data) {
    let next;
    if (taskModal.mode === "add") {
      const id = type[0] + Date.now();
      next = [...tasks, { id, group: data.group, text: data.text, freq: data.freq, valueLabel: data.valueLabel }];
    } else {
      next = tasks.map((t) => (t.id === taskModal.id ? { ...t, group: data.group, text: data.text, freq: data.freq, valueLabel: data.valueLabel } : t));
    }
    setTasks(next);
    await storageSet(`tasks:${type}:v4`, next);
    setTaskModal(null);
  }
  async function deleteTask() {
    const next = tasks.filter((t) => t.id !== taskModal.id);
    setTasks(next);
    await storageSet(`tasks:${type}:v4`, next);
    setTaskModal(null);
  }

  const groups = useMemo(() => {
    const order = [];
    const map = {};
    tasks.forEach((t) => {
      if (!map[t.group]) { map[t.group] = []; order.push(t.group); }
      map[t.group].push(t);
    });
    return order.map((g) => ({ name: g, items: map[g] }));
  }, [tasks]);

  const doneCount = Object.keys(done).length;

  if (loading) return <div className="text-center text-slate-400 py-10">Chargement…</div>;

  return (
    <div>
      <div className="flex items-center justify-between mb-3">
        <div>
          <div className="font-bold text-emerald-900" style={oswald}>{title}</div>
          <div className="text-xs text-slate-400">{doneCount}/{tasks.length} tâches faites aujourd'hui</div>
        </div>
        {isManager && (
          <button onClick={() => setManageOpen((o) => !o)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 rounded-lg px-3 py-1.5">
            {manageOpen ? "Fermer la gestion" : "Gérer les tâches"}
          </button>
        )}
      </div>

      {finished && (
        <div className="bg-emerald-50 border border-emerald-100 rounded-lg px-3 py-2 mb-3 text-sm text-emerald-800">
          Process terminé par <span className="font-semibold">{finished.by}</span> à {new Date(finished.ts).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}
        </div>
      )}

      {manageOpen && isManager && (
        <button onClick={() => setTaskModal({ mode: "add", group: groups[0]?.name || "", text: "", freq: "", valueLabel: "" })} className="w-full mb-3 py-2 rounded-lg border border-dashed border-emerald-300 text-emerald-700 text-sm font-semibold flex items-center justify-center gap-1">
          <Plus size={16} /> Ajouter une tâche
        </button>
      )}

      {groups.map((g) => (
        <div key={g.name} className="bg-white rounded-xl shadow-sm border border-slate-200 mb-3 overflow-hidden">
          <div className="px-3 py-2 bg-slate-50 border-b border-slate-100 font-bold text-slate-700 text-sm">{g.name}</div>
          <div className="divide-y divide-slate-100">
            {g.items.map((task) => {
              const d = done[task.id];
              return (
                <div key={task.id} className="flex items-start gap-2 px-3 py-2">
                  <button onClick={() => toggleTask(task)} className={"mt-0.5 w-5 h-5 rounded border shrink-0 flex items-center justify-center " + (d ? "bg-emerald-600 border-emerald-600" : "border-slate-300")}>
                    {d && <Check size={14} className="text-white" />}
                  </button>
                  <div className="flex-1 min-w-0">
                    <div className={"text-sm " + (d ? "text-slate-400 line-through" : "text-slate-700")}>{task.text}</div>
                    <div className="text-xs text-slate-400">
                      {[task.freq, d ? `${d.value !== undefined ? d.value + " · " : ""}fait par ${d.by} à ${new Date(d.ts).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}` : ""].filter(Boolean).join(" · ")}
                    </div>
                  </div>
                  {isManager && manageOpen && (
                    <button onClick={() => setTaskModal({ mode: "edit", id: task.id, group: task.group, text: task.text, freq: task.freq, valueLabel: task.valueLabel || "" })} className="text-slate-400 shrink-0">
                      <Pencil size={14} />
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      ))}

      <button onClick={finishProcess} className="w-full py-3 rounded-xl bg-amber-400 text-emerald-900 font-bold mt-2">
        Terminer le process {type === "ouverture" ? "d'ouverture" : "de fermeture"}
      </button>

      {taskModal && <TaskModal modal={taskModal} groups={groups.map((g) => g.name)} onClose={() => setTaskModal(null)} onSave={saveTask} onDelete={deleteTask} oswald={oswald} />}
      {valueModal && <ValueModal modal={valueModal} onClose={() => setValueModal(null)} onConfirm={confirmValue} oswald={oswald} />}
    </div>
  );
}

function ValueModal({ modal, onClose, onConfirm, oswald }) {
  const [value, setValue] = useState("");
  const [error, setError] = useState("");

  function submit() {
    if (!value.trim()) { setError("Merci de renseigner une valeur."); return; }
    onConfirm(value.trim());
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "340px" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-3">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.label}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        <input
          autoFocus
          value={value}
          onChange={(e) => { setValue(e.target.value); setError(""); }}
          onKeyDown={(e) => { if (e.key === "Enter") submit(); }}
          className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-2"
          placeholder="Ex: 4°C"
        />
        {error && <div className="text-rose-600 text-xs mb-2">{error}</div>}
        <button onClick={submit} className="w-full py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Valider la tâche</button>
      </div>
    </div>
  );
}

function TaskModal({ modal, groups, onClose, onSave, onDelete, oswald }) {
  const [group, setGroup] = useState(modal.group);
  const [text, setText] = useState(modal.text);
  const [freq, setFreq] = useState(modal.freq);
  const [needsValue, setNeedsValue] = useState(!!modal.valueLabel);
  const [valueLabel, setValueLabel] = useState(modal.valueLabel || "");
  const [error, setError] = useState("");

  function submit() {
    if (!text.trim() || !group.trim()) { setError("Le groupe et le texte de la tâche sont requis."); return; }
    if (needsValue && !valueLabel.trim()) { setError("Précisez ce qui doit être noté (ex: Température)."); return; }
    onSave({ group: group.trim(), text: text.trim(), freq: freq.trim(), valueLabel: needsValue ? valueLabel.trim() : "" });
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "420px" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.mode === "add" ? "Nouvelle tâche" : "Modifier la tâche"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Groupe</label>
        <input list="groups-list" value={group} onChange={(e) => setGroup(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Bar & accueil" />
        <datalist id="groups-list">
          {groups.map((g) => <option key={g} value={g} />)}
        </datalist>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Tâche</label>
        <textarea value={text} onChange={(e) => setText(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Nettoyer la tireuse" />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Fréquence (optionnel)</label>
        <input value={freq} onChange={(e) => setFreq(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: 1er lundi du mois" />

        <label className="flex items-center gap-2 text-xs font-semibold text-slate-500 mb-2">
          <input type="checkbox" checked={needsValue} onChange={(e) => setNeedsValue(e.target.checked)} />
          Demander une valeur à la validation (ex: température)
        </label>
        {needsValue && (
          <input value={valueLabel} onChange={(e) => setValueLabel(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Température (°C)" />
        )}

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- ÉVÉNEMENT (PLAN DE SALLE) ---------------- */

/* ---------------- TO DO (ACTIONS + PROJETS) ---------------- */

/* ---------------- PROGRAMMATION (tâches récurrentes) ---------------- */

function parseISODate(str) {
  return new Date(str + "T00:00:00");
}
function daysInMonthOf(y, m) {
  return new Date(y, m + 1, 0).getDate();
}
function nthWeekdayOfMonth(y, m, nth, wd) {
  const n = daysInMonthOf(y, m);
  if (nth === 5) {
    for (let d = n; d >= 1; d--) if ((new Date(y, m, d).getDay() + 6) % 7 === wd) return d;
    return null;
  }
  let c = 0;
  for (let d = 1; d <= n; d++) {
    if ((new Date(y, m, d).getDay() + 6) % 7 === wd) {
      c++;
      if (c === nth) return d;
    }
  }
  return null;
}
const NTH_LABELS = { 1: "1er", 2: "2e", 3: "3e", 4: "4e", 5: "dernier" };
function describeFreq(f) {
  if (!f) return "";
  const n = Math.max(1, Number(f.every) || 1);
  if (f.unit === "day") return n === 1 ? "Tous les jours" : "Tous les " + n + " jours";
  if (f.unit === "week") {
    const days = (f.weekdays && f.weekdays.length ? [...f.weekdays].sort() : []).map((i) => DAY_NAMES[i].toLowerCase()).join(", ");
    return (n === 1 ? "Chaque semaine" : "Toutes les " + n + " semaines") + (days ? " · " + days : "");
  }
  const every = n === 1 ? "Tous les mois" : "Tous les " + n + " mois";
  if (f.mode === "nth") return every + " · le " + NTH_LABELS[f.nth || 1] + " " + DAY_NAMES[f.weekday || 0].toLowerCase();
  if (f.monthDay === "last") return every + " · le dernier jour";
  return every + " · le " + (Number(f.monthDay) || 1);
}
function recOccurrences(rec, fromISO, toISO) {
  const out = [];
  const f = rec.freq || {};
  const start = rec.startDate || toISO;
  const from = fromISO > start ? fromISO : start;
  if (from > toISO) return out;
  const every = Math.max(1, Number(f.every) || 1);
  const startD = parseISODate(start);
  const toD = parseISODate(toISO);
  if (f.unit === "day") {
    for (let d = new Date(startD); d <= toD; d = addDays(d, every)) {
      const iso = isoDate(d);
      if (iso >= from) out.push(iso);
    }
  } else if (f.unit === "week") {
    const wds = f.weekdays && f.weekdays.length ? [...f.weekdays].sort() : [(startD.getDay() + 6) % 7];
    for (let w = mondayOf(startD); w <= toD; w = addDays(w, 7 * every)) {
      wds.forEach((i) => {
        const iso = isoDate(addDays(w, i));
        if (iso >= from && iso <= toISO && iso >= start) out.push(iso);
      });
    }
  } else {
    let y = startD.getFullYear();
    let mo = startD.getMonth();
    while (new Date(y, mo, 1) <= toD) {
      let day;
      if (f.mode === "nth") day = nthWeekdayOfMonth(y, mo, f.nth || 1, f.weekday || 0);
      else day = Math.min(f.monthDay === "last" ? 31 : Number(f.monthDay) || startD.getDate(), daysInMonthOf(y, mo));
      if (day) {
        const iso = isoDate(new Date(y, mo, day));
        if (iso >= from && iso <= toISO && iso >= start) out.push(iso);
      }
      mo += every;
      y += Math.floor(mo / 12);
      mo = mo % 12;
    }
  }
  return out;
}
function nextOccurrence(rec) {
  const today = isoDate(new Date());
  const occ = recOccurrences(rec, today, isoDate(addDays(new Date(), 400)));
  return occ[0] || null;
}
// Génère, pour chaque modèle actif, la dernière occurrence échue, sauf si une occurrence précédente est encore ouverte (elle reste active).
function generateFromRecs(recs, existing, todayISO, build, isOpen) {
  const created = [];
  let changed = false;
  const open = new Set(existing.filter(isOpen).map((x) => x.recId).filter(Boolean));
  const ids = new Set(existing.map((x) => x.id));
  const floor = isoDate(addDays(parseISODate(todayISO), -60));
  const nextRecs = recs.map((rec) => {
    if (rec.active === false) return rec;
    const after = rec.lastGen ? isoDate(addDays(parseISODate(rec.lastGen), 1)) : rec.startDate || todayISO;
    const occ = recOccurrences(rec, after > floor ? after : floor, todayISO);
    if (!occ.length) return rec;
    const d = occ[occ.length - 1];
    const id = "rec-" + rec.id + "-" + d;
    if (!ids.has(id) && !open.has(rec.id)) {
      created.push(build(rec, d, id));
      ids.add(id);
      open.add(rec.id);
    }
    changed = true;
    return { ...rec, lastGen: d };
  });
  return { recs: nextRecs, created, changed };
}
function buildTodoFromRec(rec, d, id) {
  return {
    id,
    text: rec.text,
    date: d,
    assignees: rec.assignees && rec.assignees.length ? rec.assignees : ["Tout le monde"],
    priority: rec.priority || "moyenne",
    comment: rec.comment || "",
    freq: describeFreq(rec.freq),
    recId: rec.id,
    done: false,
    doneBy: null,
    doneTs: null,
    createdBy: "Programmation",
    createdTs: Date.now(),
  };
}
function buildCommFromRec(rec, d, id) {
  return {
    id,
    eventId: "",
    eventDate: d,
    eventLabel: rec.text,
    channels: [{ key: rec.channelKey || "reseaux", label: rec.channelLabel || "", date: d, done: false }],
    assignee: rec.assignees && rec.assignees[0] ? rec.assignees[0] : "Tout le monde",
    comment: rec.comment || "",
    recId: rec.id,
    archived: false,
    createdBy: "Programmation",
    createdTs: Date.now(),
  };
}

function RecurringModal({ kind, recs, saveRecs, allNames, employees, isManager, oswald, onClose, rules, saveRules, eventGroups }) {
  const [editor, setEditor] = useState(null);
  const [tab, setTab] = useState("rec");
  const title = kind === "comm" ? "Communications programmées" : "Tâches programmées";

  async function handleSave(data) {
    let next;
    if (editor.mode === "add") {
      next = [...recs, { id: "r" + Date.now().toString(36), active: true, lastGen: null, ...data }];
    } else {
      next = recs.map((r) => (r.id === editor.id ? { ...r, ...data } : r));
    }
    await saveRecs(next);
    setEditor(null);
  }
  async function handleDelete(id) {
    await saveRecs(recs.filter((r) => r.id !== id));
    setEditor(null);
  }
  async function toggleActive(id) {
    await saveRecs(recs.map((r) => (r.id === id ? { ...r, active: r.active === false } : r)));
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "560px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-1">
          <div className="font-bold text-emerald-900 flex items-center gap-1.5" style={oswald}><Repeat size={16} /> {title}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>
        {kind === "comm" && (
          <div className="flex rounded-lg border border-slate-200 overflow-hidden mb-3">
            {[["rec", "À date fixe"], ["type", "Par type d'évènement"]].map(([k, l]) => (
              <button key={k} onClick={() => setTab(k)} className={"flex-1 text-xs font-bold py-1.5 " + (tab === k ? "bg-emerald-600 text-white" : "bg-white text-slate-500")}>{l}</button>
            ))}
          </div>
        )}
        {kind === "comm" && tab === "type" ? (
          <CommRulesForm rules={rules} saveRules={saveRules} eventGroups={eventGroups} allNames={allNames} onDone={onClose} />
        ) : (
        <>
        <p className="text-xs text-slate-400 mb-3">
          {kind === "comm"
            ? "Ces communications sont ajoutées automatiquement à la liste à chaque échéance. Tant qu'une occurrence n'est pas faite, elle reste active."
            : "Ces tâches sont ajoutées automatiquement à la liste des actions à chaque échéance. Tant qu'une occurrence n'est pas faite, elle reste active."}
        </p>

        <button
          onClick={() => setEditor({ mode: "add", text: "", assignees: ["Tout le monde"], priority: "moyenne", comment: "", freq: { unit: "week", every: 1, weekdays: [0], mode: "date", monthDay: 1, nth: 1, weekday: 0 }, startDate: isoDate(new Date()), list: "team", channelKey: "reseaux", channelLabel: "" })}
          className="w-full mb-3 py-2 rounded-lg border border-dashed border-emerald-300 text-emerald-700 text-sm font-semibold flex items-center justify-center gap-1"
        >
          <Plus size={16} /> {kind === "comm" ? "Nouvelle communication programmée" : "Nouvelle tâche programmée"}
        </button>

        {recs.length === 0 ? (
          <div className="text-center text-slate-400 py-6 text-sm">Rien de programmé pour l'instant.</div>
        ) : (
          <div className="border border-slate-200 rounded-xl divide-y divide-slate-100">
            {recs.map((r) => {
              const nx = nextOccurrence(r);
              return (
                <div key={r.id} className={"px-3 py-2.5 flex items-start gap-2 " + (r.active === false ? "opacity-50" : "")}>
                  <div className="min-w-0 flex-1">
                    <div className="text-sm font-semibold text-slate-700">{r.text}</div>
                    <div className="flex flex-wrap items-center gap-1.5 mt-1">
                      <span className="text-xs bg-amber-50 text-amber-700 rounded px-1.5 py-0.5">{describeFreq(r.freq)}</span>
                      {nx && r.active !== false && <span className="text-xs bg-slate-100 text-slate-500 rounded px-1.5 py-0.5">Prochaine : {fmtDateFR(nx)}</span>}
                      {(r.assignees || []).map((n) => <PersonPill key={n} name={n} employees={employees} />)}
                      {kind === "todo" && r.list === "managers" && <span className="text-xs bg-indigo-50 text-indigo-700 rounded px-1.5 py-0.5">Managers</span>}
                    </div>
                  </div>
                  <button onClick={() => toggleActive(r.id)} className="text-xs font-semibold text-slate-500 border border-slate-200 rounded px-1.5 py-0.5 shrink-0">{r.active === false ? "Activer" : "Pause"}</button>
                  <button onClick={() => setEditor({ mode: "edit", ...r })} className="text-slate-400 shrink-0"><Pencil size={14} /></button>
                </div>
              );
            })}
          </div>
        )}
        </>
        )}
      </div>
      {editor && <RecurringEditor kind={kind} editor={editor} allNames={allNames} isManager={isManager} oswald={oswald} onClose={() => setEditor(null)} onSave={handleSave} onDelete={() => handleDelete(editor.id)} />}
    </div>
  );
}

function RecurringEditor({ kind, editor, allNames, isManager, oswald, onClose, onSave, onDelete }) {
  const [text, setText] = useState(editor.text || "");
  const [assignees, setAssignees] = useState(editor.assignees && editor.assignees.length ? (kind === "todo" ? editor.assignees : [editor.assignees[0]]) : ["Tout le monde"]);
  const [priority, setPriority] = useState(editor.priority || "moyenne");
  const [comment, setComment] = useState(editor.comment || "");
  const [freq, setFreq] = useState({ unit: "week", every: 1, weekdays: [0], mode: "date", monthDay: 1, nth: 1, weekday: 0, ...(editor.freq || {}) });
  const [startDate, setStartDate] = useState(editor.startDate || isoDate(new Date()));
  const [list, setList] = useState(editor.list || "team");
  const [channelKey, setChannelKey] = useState(editor.channelKey || "reseaux");
  const [channelLabel, setChannelLabel] = useState(editor.channelLabel || "");
  const [error, setError] = useState("");
  const upd = (patch) => setFreq((f) => ({ ...f, ...patch }));
  function toggleName(n) {
    setAssignees((cur) => {
      if (kind !== "todo" || n === "Tout le monde") return [n];
      const base = cur.filter((x) => x !== "Tout le monde");
      const next = base.includes(n) ? base.filter((x) => x !== n) : [...base, n];
      return next.length ? next : ["Tout le monde"];
    });
  }
  const chip = (on) => "text-xs font-semibold rounded-full px-2.5 py-1 border " + (on ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500");

  function submit() {
    if (!text.trim()) { setError(kind === "comm" ? "Décrivez la communication." : "Le texte de la tâche est requis."); return; }
    if (freq.unit === "week" && (!freq.weekdays || freq.weekdays.length === 0)) { setError("Choisissez au moins un jour de la semaine."); return; }
    onSave({ text: text.trim(), assignees, priority, comment, freq, startDate, list, channelKey, channelLabel });
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 60 }} onClick={(e) => { e.stopPropagation(); onClose(); }}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "440px", maxHeight: "90vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{editor.mode === "add" ? "Nouvelle programmation" : "Modifier la programmation"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">{kind === "comm" ? "Communication" : "Tâche"}</label>
        <textarea value={text} onChange={(e) => setText(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder={kind === "comm" ? "Ex: Publier le planning du mois" : "Ex: Ménage badminton"} />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Fréquence</label>
        <div className="flex items-center gap-2 mb-2">
          <span className="text-sm text-slate-600">Tous les</span>
          <input type="number" min="1" max="52" value={freq.every} onChange={(e) => upd({ every: Math.max(1, Number(e.target.value) || 1) })} className="w-16 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
          <select value={freq.unit} onChange={(e) => upd({ unit: e.target.value })} className="flex-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm">
            <option value="day">jour(s)</option>
            <option value="week">semaine(s)</option>
            <option value="month">mois</option>
          </select>
        </div>

        {freq.unit === "week" && (
          <div className="flex flex-wrap gap-1.5 mb-3">
            {DAY_NAMES.map((d, i) => {
              const on = (freq.weekdays || []).includes(i);
              return (
                <button key={d} onClick={() => upd({ weekdays: on ? freq.weekdays.filter((x) => x !== i) : [...(freq.weekdays || []), i] })} className={chip(on)}>{DAY_SHORT[i]}</button>
              );
            })}
          </div>
        )}

        {freq.unit === "month" && (
          <div className="mb-3">
            <div className="grid grid-cols-2 gap-1.5 mb-2">
              <button onClick={() => upd({ mode: "date" })} className={"py-1.5 rounded-lg text-xs font-bold border " + (freq.mode !== "nth" ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>Un jour du mois</button>
              <button onClick={() => upd({ mode: "nth" })} className={"py-1.5 rounded-lg text-xs font-bold border " + (freq.mode === "nth" ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>Un jour de semaine</button>
            </div>
            {freq.mode === "nth" ? (
              <div className="flex gap-2">
                <select value={freq.nth} onChange={(e) => upd({ nth: Number(e.target.value) })} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm">
                  {[1, 2, 3, 4, 5].map((n) => <option key={n} value={n}>{NTH_LABELS[n]}</option>)}
                </select>
                <select value={freq.weekday} onChange={(e) => upd({ weekday: Number(e.target.value) })} className="flex-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm">
                  {DAY_NAMES.map((d, i) => <option key={d} value={i}>{d}</option>)}
                </select>
              </div>
            ) : (
              <div className="flex items-center gap-2">
                <span className="text-sm text-slate-600">Le</span>
                <input type="number" min="1" max="31" disabled={freq.monthDay === "last"} value={freq.monthDay === "last" ? "" : freq.monthDay} onChange={(e) => upd({ monthDay: Math.min(31, Math.max(1, Number(e.target.value) || 1)) })} className="w-16 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
                <label className="flex items-center gap-1.5 text-xs text-slate-600">
                  <input type="checkbox" checked={freq.monthDay === "last"} onChange={(e) => upd({ monthDay: e.target.checked ? "last" : 1 })} /> dernier jour
                </label>
              </div>
            )}
          </div>
        )}

        <div className="text-xs text-amber-700 bg-amber-50 rounded-lg px-2.5 py-1.5 mb-3">{describeFreq(freq)}</div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">À partir du</label>
        <input type="date" value={startDate} onChange={(e) => setStartDate(e.target.value)} className="w-full border border-slate-200 rounded-lg px-2 py-2 text-sm mb-3" />

        {kind === "comm" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Canal</label>
            <div className="flex flex-wrap gap-1.5 mb-3">
              {COMM_TYPES.map((t) => (
                <button key={t.key} onClick={() => setChannelKey(t.key)} className={chip(channelKey === t.key)}>{t.label}</button>
              ))}
            </div>
            {channelKey === "autre" && (
              <input value={channelLabel} onChange={(e) => setChannelLabel(e.target.value)} placeholder="Précisez le canal" className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />
            )}
          </>
        )}

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Assigné à{kind === "todo" ? " (plusieurs possibles)" : ""}</label>
        <div className="flex flex-wrap gap-1.5 mb-3">
          <button onClick={() => toggleName("Tout le monde")} className={chip(assignees.includes("Tout le monde"))}>Tout le monde</button>
          {allNames.map((n) => (
            <button key={n} onClick={() => toggleName(n)} className={chip(assignees.includes(n))}>{n}</button>
          ))}
        </div>

        {kind === "todo" && (
          <>
            <label className="text-xs font-semibold text-slate-500 mb-1 block">Priorité</label>
            <div className="grid grid-cols-3 gap-1.5 mb-3">
              {PRIORITIES.map((pr) => (
                <button key={pr.key} onClick={() => setPriority(pr.key)} className={"py-2 rounded-lg text-xs font-bold border " + (priority === pr.key ? pr.bg + " " + pr.text + " border-transparent" : "border-slate-200 text-slate-400")}>
                  {pr.label}
                </button>
              ))}
            </div>
            {isManager && (
              <label className="flex items-center gap-2 text-xs text-slate-600 mb-3">
                <input type="checkbox" checked={list === "managers"} onChange={(e) => setList(e.target.checked ? "managers" : "team")} /> Action réservée aux managers
              </label>
            )}
          </>
        )}

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire</label>
        <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {editor.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

function TodoTab({ recTodo, saveRecTodo, profile, isManager, actions, saveActions, managerActions, saveManagerActions, projects, saveProjects, employees, oswald }) {
  const [personFilter, setPersonFilter] = useState("all");
  const [recOpen, setRecOpen] = useState(false);
  const allNames = [...employees.map((e) => e.name), ...MANAGERS];

  const todayISO = isoDate(new Date());
  const pendingAll = [...(isManager ? managerActions : []), ...actions].filter((a) => !a.done);
  const counterItems = allNames.map((n) => {
    const mine = pendingAll.filter((a) => hasAssignee(a, n));
    return { name: n, count: mine.length, late: mine.some((a) => a.date && a.date < todayISO) };
  });

  return (
    <div>
      <div className="flex justify-end mb-2">
        <button onClick={() => setRecOpen(true)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 rounded-lg px-3 py-1.5 flex items-center gap-1 bg-white">
          <Repeat size={14} /> Programmation{recTodo.length > 0 ? " (" + recTodo.length + ")" : ""}
        </button>
      </div>

      <PersonCounters items={counterItems} selected={personFilter} onSelect={setPersonFilter} total={pendingAll.length} totalLate={pendingAll.some((a) => a.date && a.date < todayISO)} employees={employees} />

      {isManager && (
        <ActionsSection
          profile={profile}
          actions={managerActions}
          saveActions={saveManagerActions}
          allNames={MANAGERS}
          personFilter={personFilter}
          oswald={oswald}
          title="Actions Managers"
          employees={employees}
        />
      )}

      <ActionsSection profile={profile} actions={actions} saveActions={saveActions} allNames={allNames} personFilter={personFilter} oswald={oswald} employees={employees} />
      <ProjectsSection profile={profile} projects={projects} saveProjects={saveProjects} allNames={allNames} personFilter={personFilter} oswald={oswald} />
      {recOpen && <RecurringModal kind="todo" recs={recTodo} saveRecs={saveRecTodo} allNames={allNames} employees={employees} isManager={isManager} oswald={oswald} onClose={() => setRecOpen(false)} />}
    </div>
  );
}

function ActionsSection({ profile, actions, saveActions, allNames, personFilter, oswald, title, employees }) {
  const [modal, setModal] = useState(null);
  const [showArchive, setShowArchive] = useState(false);

  const filtered = personFilter === "all" ? actions : actions.filter((a) => hasAssignee(a, personFilter));

  const todo = filtered
    .filter((a) => !a.done)
    .sort((a, b) => {
      const pa = PRIORITY_RANK[a.priority] ?? 3;
      const pb = PRIORITY_RANK[b.priority] ?? 3;
      if (pa !== pb) return pa - pb;
      if (a.date && b.date) return a.date.localeCompare(b.date);
      if (a.date) return -1;
      if (b.date) return 1;
      return 0;
    });
  const done = filtered.filter((a) => a.done);

  async function toggleDone(action) {
    const next = actions.map((a) =>
      a.id === action.id
        ? a.done
          ? { ...a, done: false, doneBy: null, doneTs: null }
          : { ...a, done: true, doneBy: profile.name, doneTs: Date.now() }
        : a
    );
    await saveActions(next);
  }

  async function handleSave(data) {
    let next;
    if (modal.mode === "add") {
      const id = "act-" + Date.now();
      next = [...actions, { id, text: data.text, date: data.date, assignees: data.assignees, priority: data.priority, comment: data.comment, freq: "", done: false, doneBy: null, doneTs: null, createdBy: profile.name, createdTs: Date.now() }];
    } else {
      next = actions.map((a) => (a.id === modal.id ? { ...a, text: data.text, date: data.date, assignees: data.assignees, priority: data.priority, comment: data.comment } : a));
    }
    await saveActions(next);
    setModal(null);
  }
  async function handleDelete() {
    await saveActions(actions.filter((a) => a.id !== modal.id));
    setModal(null);
  }

  return (
    <div className="mb-6">
      <div className="flex items-center justify-between mb-3">
        <div className="font-bold text-emerald-900" style={oswald}>{title || "Actions"}</div>
        <button
          onClick={() => setModal({ mode: "add", id: null, text: "", date: "", assignees: ["Tout le monde"], priority: "moyenne", comment: "" })}
          className="text-xs font-semibold text-white bg-emerald-600 rounded-lg px-3 py-1.5 flex items-center gap-1"
        >
          <Plus size={14} /> Nouvelle action
        </button>
      </div>

      {todo.length === 0 ? (
        <div className="text-center text-slate-400 py-6 text-sm">Aucune action en attente.</div>
      ) : (
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 divide-y divide-slate-100 mb-3">
          {todo.map((a) => (
            <ActionRow key={a.id} action={a} onToggle={() => toggleDone(a)} onEdit={() => setModal({ mode: "edit", ...a })} oswald={oswald} employees={employees} />
          ))}
        </div>
      )}

      {done.length > 0 && (
        <div>
          <button onClick={() => setShowArchive((s) => !s)} className="text-xs font-semibold text-slate-400 mb-2">
            {showArchive ? "Masquer" : "Voir"} les archives ({done.length})
          </button>
          {showArchive && (
            <div className="bg-white rounded-xl shadow-sm border border-slate-200 divide-y divide-slate-100">
              {done.map((a) => (
                <ActionRow key={a.id} action={a} onToggle={() => toggleDone(a)} onEdit={() => setModal({ mode: "edit", ...a })} oswald={oswald} employees={employees} />
              ))}
            </div>
          )}
        </div>
      )}

      {modal && <ActionModal modal={modal} onClose={() => setModal(null)} onSave={handleSave} onDelete={handleDelete} oswald={oswald} allNames={allNames} />}
    </div>
  );
}

function ActionRow({ action, onToggle, onEdit, oswald, employees }) {
  const overdue = action.date && !action.done && action.date < isoDate(new Date());
  const prio = PRIORITIES.find((p) => p.key === action.priority);
  return (
    <div className={"flex items-start gap-2 px-3 py-2.5 " + (overdue ? "bg-rose-50" : "")}>
      <button onClick={onToggle} className={"mt-0.5 w-5 h-5 rounded border shrink-0 flex items-center justify-center " + (action.done ? "bg-emerald-600 border-emerald-600" : "border-slate-300")}>
        {action.done && <Check size={14} className="text-white" />}
      </button>
      <div className="flex-1 min-w-0">
        <div className={"text-sm " + (action.done ? "text-slate-400 line-through" : overdue ? "text-rose-700 font-semibold" : "text-slate-700")}>{action.text}</div>
        <div className="flex flex-wrap gap-1.5 mt-1">
          {overdue && <span className="text-xs bg-rose-600 text-white font-bold rounded px-1.5 py-0.5">En retard</span>}
          {prio && <span className={"text-xs font-bold rounded px-1.5 py-0.5 " + prio.bg + " " + prio.text}>{prio.label}</span>}
          {action.date && <span className={"text-xs rounded px-1.5 py-0.5 " + (overdue ? "bg-rose-100 text-rose-700" : "bg-slate-100 text-slate-500")}>{fmtDateFR(action.date)}</span>}
          {action.freq && <span className="text-xs bg-amber-50 text-amber-700 rounded px-1.5 py-0.5">{action.freq}</span>}
          {action.done && <span className="text-xs text-slate-400">fait par {action.doneBy} le {new Date(action.doneTs).toLocaleDateString("fr-FR")}</span>}
        </div>
        {action.comment && <div className="text-xs text-slate-500 mt-1">{action.comment}</div>}
      </div>
      <div className="flex flex-col items-end gap-1 shrink-0" style={{ maxWidth: "45%" }}>
        {(action.assignees || (action.assignee ? [action.assignee] : [])).map((n) => (
          <PersonPill key={n} name={n} employees={employees} dim={action.done} />
        ))}
      </div>
      <button onClick={onEdit} className="text-slate-400 shrink-0"><Pencil size={14} /></button>
    </div>
  );
}

function ActionModal({ modal, onClose, onSave, onDelete, oswald, allNames }) {
  const [text, setText] = useState(modal.text);
  const [date, setDate] = useState(modal.date || isoDate(new Date()));
  const [assignees, setAssignees] = useState(modal.assignees && modal.assignees.length ? modal.assignees : modal.assignee ? [modal.assignee] : ["Tout le monde"]);
  const [priority, setPriority] = useState(modal.priority || "moyenne");
  const [comment, setComment] = useState(modal.comment || "");
  const [error, setError] = useState("");

  function toggleName(n) {
    setAssignees((cur) => {
      if (n === "Tout le monde") return ["Tout le monde"];
      const base = cur.filter((x) => x !== "Tout le monde");
      const next = base.includes(n) ? base.filter((x) => x !== n) : [...base, n];
      return next.length ? next : ["Tout le monde"];
    });
  }

  function submit() {
    if (!text.trim()) { setError("Le texte de l'action est requis."); return; }
    onSave({ text: text.trim(), date, assignees, priority, comment });
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "420px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.mode === "add" ? "Nouvelle action" : "Modifier l'action"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Action</label>
        <textarea value={text} onChange={(e) => setText(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Recommander des verres" />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Date</label>
        <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="w-full border border-slate-200 rounded-lg px-2 py-2 text-sm mb-3" />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Assigné à <span className="font-normal text-slate-400">(plusieurs possibles)</span></label>
        <div className="flex flex-wrap gap-1.5 mb-3">
          <button onClick={() => toggleName("Tout le monde")} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (assignees.includes("Tout le monde") ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
            Tout le monde
          </button>
          {allNames.map((n) => (
            <button key={n} onClick={() => toggleName(n)} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (assignees.includes(n) ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
              {n}
            </button>
          ))}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Priorité</label>
        <div className="grid grid-cols-3 gap-1.5 mb-3">
          {PRIORITIES.map((p) => (
            <button key={p.key} onClick={() => setPriority(p.key)} className={"py-2 rounded-lg text-xs font-bold border " + (priority === p.key ? p.bg + " " + p.text + " border-transparent" : "border-slate-200 text-slate-400")}>
              {p.label}
            </button>
          ))}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire</label>
        <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

const PROJECT_STATUSES = [
  { key: "a_faire", label: "À faire", bg: "bg-slate-100", text: "text-slate-600" },
  { key: "en_cours", label: "En cours", bg: "bg-amber-100", text: "text-amber-700" },
  { key: "termine", label: "Terminé", bg: "bg-emerald-100", text: "text-emerald-700" },
];

function ProjectsSection({ profile, projects, saveProjects, allNames, personFilter, oswald }) {
  const [modal, setModal] = useState(null);
  const [showArchive, setShowArchive] = useState(false);
  const todayISO = isoDate(new Date());

  const filtered = personFilter === "all" ? projects : projects.filter((p) => (p.assignees || []).includes(personFilter));
  const order = { a_faire: 0, en_cours: 1 };
  const active = filtered
    .filter((p) => p.status !== "termine")
    .sort((a, b) => {
      const oa = order[a.status] ?? 0;
      const ob = order[b.status] ?? 0;
      if (oa !== ob) return oa - ob;
      const overdueA = a.dueDate && a.dueDate < todayISO;
      const overdueB = b.dueDate && b.dueDate < todayISO;
      if (overdueA !== overdueB) return overdueA ? -1 : 1;
      if (a.dueDate && b.dueDate) return a.dueDate.localeCompare(b.dueDate);
      if (a.dueDate) return -1;
      if (b.dueDate) return 1;
      return 0;
    });
  const archived = filtered.filter((p) => p.status === "termine");

  async function handleSave(data) {
    let next;
    if (modal.mode === "add") {
      const id = "proj-" + Date.now();
      next = [...projects, { id, title: data.title, status: data.status, dueDate: data.dueDate, assignees: data.assignees, comment: data.comment, createdBy: profile.name, createdTs: Date.now() }];
    } else {
      next = projects.map((p) => (p.id === modal.id ? { ...p, title: data.title, status: data.status, dueDate: data.dueDate, assignees: data.assignees, comment: data.comment } : p));
    }
    await saveProjects(next);
    setModal(null);
  }
  async function handleDelete() {
    await saveProjects(projects.filter((p) => p.id !== modal.id));
    setModal(null);
  }

  return (
    <div>
      <div className="flex items-center justify-between mb-3">
        <div className="font-bold text-emerald-900" style={oswald}>Projets</div>
        <button
          onClick={() => setModal({ mode: "add", id: null, title: "", status: "a_faire", dueDate: "", assignees: [], comment: "" })}
          className="text-xs font-semibold text-white bg-emerald-600 rounded-lg px-3 py-1.5 flex items-center gap-1"
        >
          <Plus size={14} /> Nouveau projet
        </button>
      </div>

      {active.length === 0 ? (
        <div className="text-center text-slate-400 py-6 text-sm">Aucun projet en cours.</div>
      ) : (
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 divide-y divide-slate-100 mb-3">
          {active.map((p) => (
            <ProjectRow key={p.id} project={p} onEdit={() => setModal({ mode: "edit", ...p })} oswald={oswald} />
          ))}
        </div>
      )}

      {archived.length > 0 && (
        <div>
          <button onClick={() => setShowArchive((s) => !s)} className="text-xs font-semibold text-slate-400 mb-2">
            {showArchive ? "Masquer" : "Voir"} les archives ({archived.length})
          </button>
          {showArchive && (
            <div className="bg-white rounded-xl shadow-sm border border-slate-200 divide-y divide-slate-100">
              {archived.map((p) => (
                <ProjectRow key={p.id} project={p} onEdit={() => setModal({ mode: "edit", ...p })} oswald={oswald} />
              ))}
            </div>
          )}
        </div>
      )}

      {modal && <ProjectModal modal={modal} onClose={() => setModal(null)} onSave={handleSave} onDelete={handleDelete} oswald={oswald} allNames={allNames} />}
    </div>
  );
}

function ProjectRow({ project, onEdit, oswald }) {
  const status = PROJECT_STATUSES.find((s) => s.key === project.status) || PROJECT_STATUSES[0];
  const overdue = project.dueDate && project.status !== "termine" && project.dueDate < isoDate(new Date());
  return (
    <div className={"flex items-start gap-2 px-3 py-2.5 " + (overdue ? "bg-rose-50" : "")}>
      <div className="flex-1 min-w-0">
        <div className="flex items-center gap-2 flex-wrap">
          <div className={"text-sm font-semibold " + (overdue ? "text-rose-700" : "text-slate-700")}>{project.title}</div>
          <span className={"text-xs font-bold rounded px-1.5 py-0.5 " + status.bg + " " + status.text}>{status.label}</span>
          {overdue && <span className="text-xs bg-rose-600 text-white font-bold rounded px-1.5 py-0.5">En retard</span>}
        </div>
        {project.dueDate && (
          <div className={"text-xs mt-1 " + (overdue ? "text-rose-600 font-semibold" : "text-slate-400")}>
            Résolution : {new Date(project.dueDate + "T00:00:00").toLocaleDateString("fr-FR", { day: "numeric", month: "short", year: "numeric" })}
          </div>
        )}
        {project.assignees && project.assignees.length > 0 && (
          <div className="flex flex-wrap gap-1.5 mt-1">
            {project.assignees.map((n) => (
              <span key={n} className="text-xs bg-slate-100 text-slate-500 rounded px-1.5 py-0.5">{n}</span>
            ))}
          </div>
        )}
        {project.comment && <div className="text-xs text-slate-500 mt-1">{project.comment}</div>}
      </div>
      <button onClick={onEdit} className="text-slate-400 shrink-0"><Pencil size={14} /></button>
    </div>
  );
}

function ProjectModal({ modal, onClose, onSave, onDelete, oswald, allNames }) {
  const [title, setTitle] = useState(modal.title);
  const [status, setStatus] = useState(modal.status);
  const [dueDate, setDueDate] = useState(modal.dueDate || "");
  const [assignees, setAssignees] = useState(modal.assignees || []);
  const [comment, setComment] = useState(modal.comment || "");
  const [error, setError] = useState("");

  function toggleAssignee(n) {
    setAssignees((prev) => (prev.includes(n) ? prev.filter((x) => x !== n) : [...prev, n]));
  }

  function submit() {
    if (!title.trim()) { setError("Le titre du projet est requis."); return; }
    onSave({ title: title.trim(), status, dueDate, assignees, comment });
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5 overflow-y-auto" style={{ maxWidth: "420px", maxHeight: "88vh" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.mode === "add" ? "Nouveau projet" : "Modifier le projet"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Titre</label>
        <input value={title} onChange={(e) => setTitle(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Refaire la carte des bières" />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Date de résolution (optionnel)</label>
        <input type="date" value={dueDate} onChange={(e) => setDueDate(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Statut</label>
        <div className="grid grid-cols-3 gap-1.5 mb-3">
          {PROJECT_STATUSES.map((s) => (
            <button key={s.key} onClick={() => setStatus(s.key)} className={"py-2 rounded-lg text-xs font-bold border " + (status === s.key ? s.bg + " " + s.text + " border-transparent" : "border-slate-200 text-slate-400")}>
              {s.label}
            </button>
          ))}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Assigné à (plusieurs possibles)</label>
        <div className="flex flex-wrap gap-1.5 mb-3">
          {allNames.map((n) => (
            <button key={n} onClick={() => toggleAssignee(n)} className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (assignees.includes(n) ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-500")}>
              {n}
            </button>
          ))}
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Commentaire</label>
        <textarea value={comment} onChange={(e) => setComment(e.target.value)} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" />

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- STOCK ---------------- */

function StockTab({ products, saveProducts, checked, saveChecked, qty, saveQty, others, saveOthers, oswald }) {
  const [manageOpen, setManageOpen] = useState(false);
  const [otherName, setOtherName] = useState("");
  const [onlyOrder, setOnlyOrder] = useState(false);
  const [modal, setModal] = useState(null);

  async function toggleChecked(id) {
    const next = checked.includes(id) ? checked.filter((x) => x !== id) : [...checked, id];
    await saveChecked(next);
  }
  async function uncheckAll() {
    await saveChecked([]);
    await saveQty({});
  }
  async function changeQty(id, delta) {
    const cur = qty[id] || 0;
    const next = Math.max(0, cur + delta);
    const nextQty = { ...qty };
    if (next > 0) nextQty[id] = next;
    else delete nextQty[id];
    await saveQty(nextQty);
    const isChecked = checked.includes(id);
    if (next > 0 && !isChecked) await saveChecked([...checked, id]);
    else if (next === 0 && isChecked) await saveChecked(checked.filter((x) => x !== id));
  }

  async function addOther() {
    const t = otherName.trim();
    if (!t) return;
    await saveOthers([...others, { id: "oth-" + Date.now(), name: t, ts: Date.now() }]);
    setOtherName("");
  }

  async function saveProduct(data) {
    let next;
    if (modal.mode === "add") {
      const id = "prod-" + Date.now();
      next = [...products, { id, group: data.group, name: data.name }];
    } else {
      next = products.map((p) => (p.id === modal.id ? { ...p, group: data.group, name: data.name } : p));
    }
    await saveProducts(next);
    setModal(null);
  }
  async function deleteProduct() {
    await saveProducts(products.filter((p) => p.id !== modal.id));
    if (checked.includes(modal.id)) await saveChecked(checked.filter((x) => x !== modal.id));
    setModal(null);
  }

  const groups = useMemo(() => {
    const order = [];
    const map = {};
    products.forEach((p) => {
      if (!map[p.group]) { map[p.group] = []; order.push(p.group); }
      map[p.group].push(p);
    });
    const all = order.map((g) => ({ name: g, items: map[g] }));
    if (!onlyOrder || manageOpen) return all;
    return all.map((g) => ({ ...g, items: g.items.filter((p) => checked.includes(p.id)) })).filter((g) => g.items.length > 0);
  }, [products, onlyOrder, manageOpen, checked]);

  return (
    <div>
      <div className="flex items-center justify-between mb-3">
        <div>
          <div className="font-bold text-emerald-900" style={oswald}>Stock à commander</div>
          <div className="text-xs text-slate-400">{checked.length} produit{checked.length > 1 ? "s" : ""} manquant{checked.length > 1 ? "s" : ""}</div>
        </div>
        <button onClick={() => setManageOpen((o) => !o)} className="text-xs font-semibold text-emerald-700 border border-emerald-200 rounded-lg px-3 py-1.5">
          {manageOpen ? "Fermer la gestion" : "Gérer les produits"}
        </button>
      </div>

      <div className="flex flex-wrap gap-2 mb-3">
        <button
          onClick={() => setOnlyOrder((o) => !o)}
          className={"text-xs font-semibold rounded-lg px-3 py-1.5 border " + (onlyOrder ? "bg-rose-500 text-white border-rose-500" : "text-slate-600 border-slate-200 bg-white")}
        >
          {onlyOrder ? "✓ " : ""}À commander seulement
        </button>
        <button
          onClick={uncheckAll}
          disabled={checked.length === 0}
          className="text-xs font-semibold text-slate-500 border border-slate-200 rounded-lg px-3 py-1.5 disabled:opacity-40"
        >
          Tout décocher
        </button>
      </div>
      {onlyOrder && !manageOpen && groups.length === 0 && <div className="text-center text-slate-400 py-6 text-sm">Rien à commander pour l'instant.</div>}

      {manageOpen && (
        <button
          onClick={() => setModal({ mode: "add", id: null, group: groups[0]?.name || "", name: "" })}
          className="w-full mb-3 py-2 rounded-lg border border-dashed border-emerald-300 text-emerald-700 text-sm font-semibold flex items-center justify-center gap-1"
        >
          <Plus size={16} /> Ajouter un produit
        </button>
      )}

      {groups.map((g) => (
        <div key={g.name} className="bg-white rounded-xl shadow-sm border border-slate-200 mb-3 overflow-hidden">
          <div className="px-3 py-2 bg-slate-50 border-b border-slate-100 font-bold text-slate-700 text-sm">{g.name}</div>
          <div className="divide-y divide-slate-100">
            {g.items.map((p) => {
              const isChecked = checked.includes(p.id);
              return (
                <div key={p.id} className="flex items-center gap-2 px-3 py-2">
                  <button
                    onClick={() => toggleChecked(p.id)}
                    className={"w-5 h-5 rounded border shrink-0 flex items-center justify-center " + (isChecked ? "bg-rose-500 border-rose-500" : "border-slate-300")}
                  >
                    {isChecked && <Check size={14} className="text-white" />}
                  </button>
                  <div className={"flex-1 text-sm " + (isChecked ? "text-rose-600 font-semibold" : "text-slate-700")}>{p.name}</div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button
                      onClick={() => changeQty(p.id, -1)}
                      disabled={!qty[p.id]}
                      className="w-6 h-6 rounded border border-slate-200 text-slate-500 disabled:opacity-30 flex items-center justify-center font-bold"
                    >
                      −
                    </button>
                    <span className="w-5 text-center text-xs font-bold text-slate-600">{qty[p.id] || 0}</span>
                    <button
                      onClick={() => changeQty(p.id, 1)}
                      className="w-6 h-6 rounded border border-slate-200 text-slate-500 flex items-center justify-center font-bold"
                    >
                      +
                    </button>
                  </div>
                  {manageOpen && (
                    <button onClick={() => setModal({ mode: "edit", id: p.id, group: p.group, name: p.name })} className="text-slate-400 shrink-0">
                      <Pencil size={14} />
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      ))}

      {products.length === 0 && <div className="text-center text-slate-400 py-10">Aucun produit pour l'instant.</div>}

      <div className="bg-white rounded-xl shadow-sm border border-slate-200 mb-3 overflow-hidden">
        <div className="px-3 py-2 bg-slate-50 border-b border-slate-100 font-bold text-slate-700 text-sm">Autres</div>
        <div className="divide-y divide-slate-100">
          {others.map((o) => (
            <div key={o.id} className="flex items-center gap-2 px-3 py-2">
              <div className="flex-1 text-sm text-rose-600 font-semibold">{o.name}</div>
              <button onClick={() => saveOthers(others.filter((x) => x.id !== o.id))} title="Supprimer (réglé)" className="text-slate-400 hover:text-rose-600 shrink-0"><Trash2 size={16} /></button>
            </div>
          ))}
          {others.length === 0 && <div className="px-3 py-3 text-xs text-slate-400">Rien d'autre à commander.</div>}
        </div>
        <div className="flex gap-2 p-2 border-t border-slate-100">
          <input
            value={otherName}
            onChange={(e) => setOtherName(e.target.value)}
            onKeyDown={(e) => { if (e.key === "Enter") addOther(); }}
            placeholder="Autre besoin (ex: ampoule terrain 3)"
            className="flex-1 border border-slate-200 rounded-lg px-3 py-2 text-sm"
          />
          <button onClick={addOther} title="Ajouter" className="w-10 rounded-lg bg-emerald-600 text-white flex items-center justify-center"><Plus size={18} /></button>
        </div>
      </div>

      {modal && <StockProductModal modal={modal} groups={groups.map((g) => g.name)} onClose={() => setModal(null)} onSave={saveProduct} onDelete={deleteProduct} oswald={oswald} />}
    </div>
  );
}

function StockProductModal({ modal, groups, onClose, onSave, onDelete, oswald }) {
  const [group, setGroup] = useState(modal.group);
  const [name, setName] = useState(modal.name);
  const [error, setError] = useState("");

  function submit() {
    if (!name.trim() || !group.trim()) { setError("Le groupe et le nom du produit sont requis."); return; }
    onSave({ group: group.trim(), name: name.trim() });
  }

  return (
    <div className="fixed inset-0 flex items-center justify-center p-4" style={{ background: "rgba(15, 23, 42, 0.5)", zIndex: 50 }} onClick={onClose}>
      <div className="bg-white rounded-2xl w-full p-5" style={{ maxWidth: "380px" }} onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <div className="font-bold text-emerald-900" style={oswald}>{modal.mode === "add" ? "Nouveau produit" : "Modifier le produit"}</div>
          <button onClick={onClose} className="text-slate-400"><X size={20} /></button>
        </div>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Groupe</label>
        <input list="stock-groups-list" value={group} onChange={(e) => setGroup(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Planche" />
        <datalist id="stock-groups-list">
          {groups.map((g) => <option key={g} value={g} />)}
        </datalist>

        <label className="text-xs font-semibold text-slate-500 mb-1 block">Produit</label>
        <input value={name} onChange={(e) => setName(e.target.value)} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-3" placeholder="Ex: Chorizo" />

        {error && <div className="text-rose-600 text-xs mb-3">{error}</div>}

        <div className="flex gap-2">
          {modal.mode === "edit" && (
            <button onClick={onDelete} className="px-3 py-2 rounded-lg border border-rose-200 text-rose-600 flex items-center gap-1 text-sm font-semibold">
              <Trash2 size={16} /> Supprimer
            </button>
          )}
          <button onClick={submit} className="flex-1 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm">Enregistrer</button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- HISTORIQUE ---------------- */

function HistoriqueTab({ oswald }) {
  const [loading, setLoading] = useState(true);
  const [days, setDays] = useState([]);
  const [typeFilter, setTypeFilter] = useState("all");
  const [nameFilter, setNameFilter] = useState("");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [tempOnly, setTempOnly] = useState(false);

  useEffect(() => {
    (async () => {
      setLoading(true);
      const [tasksO, tasksF, doneO, doneF, checklistO, checklistF] = await Promise.all([
        storageGet("tasks:ouverture:v4", []),
        storageGet("tasks:fermeture:v4", []),
        storageListByPrefix("process-done:ouverture:"),
        storageListByPrefix("process-done:fermeture:"),
        storageListByPrefix("checklist:ouverture:"),
        storageListByPrefix("checklist:fermeture:"),
      ]);

      const map = {};
      function ensure(date) {
        if (!map[date]) map[date] = { date, ouverture: null, fermeture: null };
        return map[date];
      }
      function initType(rec, type) {
        if (!rec[type]) rec[type] = { finished: null, doneTasks: [], notDoneTasks: [] };
        return rec[type];
      }

      doneO.forEach(({ key, value }) => {
        const date = key.split(":")[2];
        if (!date) return;
        initType(ensure(date), "ouverture").finished = value;
      });
      doneF.forEach(({ key, value }) => {
        const date = key.split(":")[2];
        if (!date) return;
        initType(ensure(date), "fermeture").finished = value;
      });

      function applyChecklist(entries, type, tasksList) {
        const taskById = {};
        tasksList.forEach((t) => { taskById[t.id] = t; });
        entries.forEach(({ key, value }) => {
          const date = key.split(":")[2];
          if (!date) return;
          const slot = initType(ensure(date), type);
          const doneIds = new Set(Object.keys(value || {}));
          Object.entries(value || {}).forEach(([taskId, d]) => {
            if (!d) return;
            const task = taskById[taskId];
            slot.doneTasks.push({ taskId, text: task ? task.text : taskId, by: d.by, ts: d.ts, value: d.value });
          });
          tasksList.forEach((t) => {
            if (!doneIds.has(t.id)) slot.notDoneTasks.push({ taskId: t.id, text: t.text });
          });
        });
      }
      applyChecklist(checklistO, "ouverture", tasksO);
      applyChecklist(checklistF, "fermeture", tasksF);

      const list = Object.values(map).sort((a, b) => b.date.localeCompare(a.date));
      setDays(list);
      setLoading(false);
    })();
  }, []);

  const filtered = days.filter((d) => {
    if (typeFilter === "ouverture" && !d.ouverture) return false;
    if (typeFilter === "fermeture" && !d.fermeture) return false;
    if (dateFrom && d.date < dateFrom) return false;
    if (dateTo && d.date > dateTo) return false;
    if (nameFilter.trim()) {
      const q = nameFilter.trim().toLowerCase();
      const names = [
        d.ouverture && d.ouverture.finished ? d.ouverture.finished.by : null,
        d.fermeture && d.fermeture.finished ? d.fermeture.finished.by : null,
        ...((d.ouverture && d.ouverture.doneTasks) || []).map((v) => v.by),
        ...((d.fermeture && d.fermeture.doneTasks) || []).map((v) => v.by),
      ].filter(Boolean);
      if (!names.some((n) => n.toLowerCase().includes(q))) return false;
    }
    return true;
  });

  const tempEntries = [];
  days.forEach((d) => {
    ["ouverture", "fermeture"].forEach((type) => {
      const rec = d[type];
      if (!rec) return;
      rec.doneTasks.forEach((t) => {
        if (t.value !== undefined) tempEntries.push({ date: d.date, type, ...t });
      });
    });
  });
  tempEntries.sort((a, b) => b.date.localeCompare(a.date) || b.ts - a.ts);
  const filteredTemps = tempEntries.filter((t) => {
    if (dateFrom && t.date < dateFrom) return false;
    if (dateTo && t.date > dateTo) return false;
    if (nameFilter.trim() && !(t.by || "").toLowerCase().includes(nameFilter.trim().toLowerCase())) return false;
    return true;
  });

  if (loading) return <div className="text-center text-slate-400 py-10">Chargement…</div>;

  return (
    <div>
      <div className="flex items-center justify-between mb-3 gap-2">
        <div className="font-bold text-emerald-900" style={oswald}>Historique</div>
        <button
          onClick={() => setTempOnly((v) => !v)}
          className={"text-xs font-semibold rounded-lg px-3 py-1.5 border shrink-0 " + (tempOnly ? "bg-sky-600 text-white border-sky-600" : "border-sky-200 text-sky-700")}
        >
          {tempOnly ? "Tout l'historique" : "Températures uniquement"}
        </button>
      </div>

      <div className="flex flex-wrap items-center gap-2 mb-4">
        {!tempOnly && (
          <select value={typeFilter} onChange={(e) => setTypeFilter(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm">
            <option value="all">Tous</option>
            <option value="ouverture">Ouverture</option>
            <option value="fermeture">Fermeture</option>
          </select>
        )}
        <div className="flex items-center gap-1">
          <input type="date" value={dateFrom} onChange={(e) => setDateFrom(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
          <span className="text-xs text-slate-400">à</span>
          <input type="date" value={dateTo} onChange={(e) => setDateTo(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
        </div>
        <input
          value={nameFilter}
          onChange={(e) => setNameFilter(e.target.value)}
          placeholder="Filtrer par personne..."
          className="flex-1 border border-slate-200 rounded-lg px-3 py-1.5 text-sm"
        />
      </div>

      {tempOnly ? (
        filteredTemps.length === 0 ? (
          <div className="text-center text-slate-400 py-10">Aucune température enregistrée.</div>
        ) : (
          <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100">
            {filteredTemps.map((t, i) => (
              <div key={i} className="flex items-center justify-between px-3 py-2.5 gap-2">
                <div className="min-w-0">
                  <div className="text-sm font-semibold text-slate-700">{t.text}</div>
                  <div className="text-xs text-slate-400 capitalize">
                    {new Date(t.date + "T00:00:00").toLocaleDateString("fr-FR", { weekday: "short", day: "numeric", month: "short" })} · {t.type} · {t.by} à {new Date(t.ts).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}
                  </div>
                </div>
                <span className="text-sm font-bold text-sky-700 bg-sky-50 rounded px-2 py-1 shrink-0">{t.value}</span>
              </div>
            ))}
          </div>
        )
      ) : filtered.length === 0 ? (
        <div className="text-center text-slate-400 py-10">Aucun historique pour cette période.</div>
      ) : (
        <div className="space-y-3">
          {filtered.map((d) => (
            <div key={d.date} className="bg-white rounded-xl border border-slate-200 overflow-hidden">
              <div className="px-3 py-2 bg-slate-50 border-b border-slate-100 font-bold text-slate-700 text-sm capitalize">
                {new Date(d.date + "T00:00:00").toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long", year: "numeric" })}
              </div>
              <div className="divide-y divide-slate-100">
                {(typeFilter === "all" || typeFilter === "ouverture") && d.ouverture && (
                  <HistoriqueRow label="Ouverture" record={d.ouverture} />
                )}
                {(typeFilter === "all" || typeFilter === "fermeture") && d.fermeture && (
                  <HistoriqueRow label="Fermeture" record={d.fermeture} />
                )}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

function HistoriqueRow({ label, record }) {
  const [open, setOpen] = useState(false);
  const total = record.doneTasks.length + record.notDoneTasks.length;
  const temps = record.doneTasks.filter((t) => t.value !== undefined);

  return (
    <div className="px-3 py-2.5">
      <div className="flex items-center justify-between gap-2">
        <span className="text-sm font-semibold text-slate-700">{label}</span>
        {record.finished ? (
          <span className="text-xs text-emerald-600 font-semibold text-right">
            Terminé par {record.finished.by} à {new Date(record.finished.ts).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}
          </span>
        ) : (
          <span className="text-xs text-slate-400">Non terminé</span>
        )}
      </div>

      {temps.length > 0 && (
        <div className="mt-1.5 flex flex-wrap gap-1.5">
          {temps.map((v, i) => (
            <span key={i} className="text-xs bg-sky-50 text-sky-700 rounded px-1.5 py-0.5">
              {v.text} : {v.value}
            </span>
          ))}
        </div>
      )}

      {total > 0 && (
        <button onClick={() => setOpen((o) => !o)} className="text-xs text-emerald-700 font-semibold mt-1.5">
          {open ? "Masquer" : "Voir"} le détail des tâches ({record.doneTasks.length}/{total})
        </button>
      )}

      {open && (
        <div className="mt-2 space-y-1">
          {record.doneTasks.map((t, i) => (
            <div key={"d" + i} className="flex items-center gap-1.5 text-xs">
              <Check size={12} className="text-emerald-600 shrink-0" />
              <span className="text-slate-600">{t.text}</span>
              <span className="text-slate-400">— {t.by} à {new Date(t.ts).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}</span>
            </div>
          ))}
          {record.notDoneTasks.map((t, i) => (
            <div key={"n" + i} className="flex items-center gap-1.5 text-xs">
              <X size={12} className="text-rose-400 shrink-0" />
              <span className="text-slate-400">{t.text}</span>
              <span className="text-rose-400">— non fait</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

/* ---------------- CP ---------------- */





function CPTab({ markers, employees, oswald }) {
  const cpEntries = markers.filter((m) => m.type === "cp").sort((a, b) => a.date.localeCompare(b.date));
  const totals = {};
  cpEntries.forEach((m) => {
    totals[m.employee] = (totals[m.employee] || 0) + (m.hours ?? 7);
  });
  const fmtDays = (h) => {
    const d = Math.round((h / 7) * 10) / 10;
    return String(d).replace(".", ",") + " j";
  };
  const byMonth = {};
  cpEntries.forEach((m) => {
    const k = m.date.slice(0, 7);
    (byMonth[k] = byMonth[k] || []).push(m);
  });
  const months = Object.keys(byMonth).sort().reverse();

  return (
    <div>
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Congés payés</div>
      <p className="text-xs text-slate-400 mb-3">
        Pour poser un CP : onglet Planning → « Modifier » → cliquez sur la ligne de l'employé → « Congé payé ». Par défaut la journée entière (7h), ajustable.
      </p>

      {Object.keys(totals).length > 0 && (
        <div className="flex flex-wrap gap-2 mb-4">
          {employees.map((e) =>
            totals[e.name] ? (
              <div key={e.id} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-slate-50">
                <span className={"w-2.5 h-2.5 rounded-full " + empColor(e.name, employees).bg} />
                <span className="text-sm font-semibold text-slate-700">{e.name}</span>
                <span className="text-sm font-bold text-slate-900" style={oswald}>{fmtDays(totals[e.name])}</span>
              </div>
            ) : null
          )}
        </div>
      )}

      {cpEntries.length === 0 ? (
        <div className="text-center text-slate-400 py-10">Aucun CP posé pour l'instant.</div>
      ) : (
        months.map((k) => {
          const label = new Date(k + "-01T00:00:00").toLocaleDateString("fr-FR", { month: "long", year: "numeric" });
          const sum = byMonth[k].reduce((t, m) => t + (m.hours ?? 7), 0);
          return (
            <div key={k} className="mb-4">
              <div className="flex items-center justify-between mb-1.5">
                <div className="text-xs font-bold text-slate-500 uppercase tracking-wide">{label}</div>
                <div className="text-xs font-semibold text-slate-400">{fmtDays(sum)}</div>
              </div>
              <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100">
                {byMonth[k].map((m) => (
                  <div key={m.id} className="flex items-center justify-between px-3 py-2.5 gap-2">
                    <span className="text-sm font-semibold text-slate-700">{m.employee}</span>
                    <span className="text-sm text-slate-500 capitalize">
                      {new Date(m.date + "T00:00:00").toLocaleDateString("fr-FR", { weekday: "short", day: "numeric", month: "short", year: "numeric" })}
                      {(m.hours ?? 7) < 7 && <span className="ml-2 text-xs font-bold text-slate-600 normal-case">({fmtHoursLabel(m.hours)})</span>}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          );
        })
      )}
    </div>
  );
}

/* ---------------- RÉGLAGES ---------------- */

function SettingsTab({ onCascade, eventEntries, employees, saveEmployees, eventGroups, saveEventGroups, saveActions, saveEventEntries, commDisabledTypes, saveCommDisabledTypes, oswald }) {
  const [name, setName] = useState("");
  const [confirmId, setConfirmId] = useState(null);
  const [error, setError] = useState("");
  const [newColor, setNewColor] = useState(null);
  const [colorEditId, setColorEditId] = useState(null);
  const [renameId, setRenameId] = useState(null);
  const [renameText, setRenameText] = useState("");

  const renameDone = useRef(false);
  async function commitRename(emp) {
    if (renameDone.current) return;
    renameDone.current = true;
    const t = renameText.trim();
    if (!t || t === emp.name) { setRenameId(null); return; }
    if (employees.some((e) => e.id !== emp.id && e.name.toLowerCase() === t.toLowerCase())) { setError("Ce prénom existe déjà."); renameDone.current = false; return; }
    await onCascade(emp.name, t);
    await saveEmployees(employees.map((e) => (e.id === emp.id ? { ...e, name: t } : e)));
    setRenameId(null);
    setError("");
  }
  const palette = (current, onPick) => (
    <div className="flex flex-wrap gap-1.5">
      {EMP_PALETTE.map((col, i) => (
        <button key={i} type="button" onClick={() => onPick(i)} aria-label={"Couleur " + (i + 1)}
          className={"w-6 h-6 rounded-full " + col.bg + (current === i ? " ring-2 ring-offset-2 ring-emerald-700" : "")} />
      ))}
    </div>
  );

  async function addEmployee() {
    const trimmed = name.trim();
    if (!trimmed) return;
    if (employees.some((e) => e.name.toLowerCase() === trimmed.toLowerCase())) {
      setError("Cet employé existe déjà.");
      return;
    }
    const colorIdx = newColor !== null ? newColor : employees.length % EMP_PALETTE.length;
    const next = [...employees, { id: "emp-" + Date.now(), name: trimmed, colorIdx, weeklyHours: 35 }];
    await saveEmployees(next);
    setName("");
    setNewColor(null);
    setError("");
  }
  async function removeEmployee(id) {
    const emp = employees.find((e) => e.id === id);
    if (emp) await onCascade(emp.name, null);
    await saveEmployees(employees.filter((e) => e.id !== id));
    setConfirmId(null);
  }
  async function moveEmployee(id, dir) {
    const i = employees.findIndex((e) => e.id === id);
    const j = i + dir;
    if (i < 0 || j < 0 || j >= employees.length) return;
    const next = [...employees];
    [next[i], next[j]] = [next[j], next[i]];
    await saveEmployees(next);
  }
  async function toggleComm(id) {
    await saveEmployees(employees.map((e) => (e.id === id ? { ...e, doesComm: !e.doesComm } : e)));
  }

  return (
    <div>
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Employés</div>
      <p className="text-xs text-slate-400 mb-3">Les employés ajoutés ici apparaissent dans le sélecteur de profil (pour badger) et comme lignes dans le planning, dans l'ordre de cette liste (flèches ↑ ↓ pour le changer). Le bouton "Communication" détermine qui peut recevoir des actions dans l'onglet Communication (les managers y ont toujours accès).</p>

      <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100 mb-4">
        {employees.map((emp, idx) => {
          const c = EMP_PALETTE[emp.colorIdx % EMP_PALETTE.length];
          return (
            <div key={emp.id} className="flex flex-wrap items-center justify-between px-3 py-2.5 gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <div className="flex flex-col shrink-0">
                  <button type="button" onClick={() => moveEmployee(emp.id, -1)} disabled={idx === 0} aria-label="Monter" title="Monter dans le planning" className={idx === 0 ? "text-slate-200" : "text-slate-500"}><ChevronUp size={16} /></button>
                  <button type="button" onClick={() => moveEmployee(emp.id, 1)} disabled={idx === employees.length - 1} aria-label="Descendre" title="Descendre dans le planning" className={idx === employees.length - 1 ? "text-slate-200" : "text-slate-500"}><ChevronDown size={16} /></button>
                </div>
                <button type="button" onClick={() => setColorEditId(colorEditId === emp.id ? null : emp.id)} title="Changer la couleur" aria-label="Changer la couleur" className={"w-4 h-4 rounded-full shrink-0 " + c.bg} />
                {renameId === emp.id ? (
                  <input autoFocus value={renameText} onChange={(e) => setRenameText(e.target.value)}
                    onKeyDown={(e) => { if (e.key === "Enter") commitRename(emp); if (e.key === "Escape") { renameDone.current = true; setRenameId(null); } }}
                    onBlur={() => commitRename(emp)}
                    className="border border-slate-300 rounded px-2 py-0.5 text-sm font-semibold w-32" />
                ) : (
                  <>
                    <span className="text-sm font-semibold text-slate-700 truncate">{emp.name}</span>
                    <button type="button" onClick={() => { renameDone.current = false; setRenameId(emp.id); setRenameText(emp.name); }} title="Modifier le prénom" aria-label="Modifier le prénom" className="text-slate-400 shrink-0"><Pencil size={14} /></button>
                  </>
                )}
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <WeeklyHoursInput value={emp.weeklyHours ?? 35} onCommit={(v) => saveEmployees(employees.map((e) => (e.id === emp.id ? { ...e, weeklyHours: v } : e)))} />
                <button
                  onClick={() => toggleComm(emp.id)}
                  className={"text-xs font-semibold rounded-lg px-2 py-1 border " + (emp.doesComm ? "bg-violet-600 text-white border-violet-600" : "border-slate-200 text-slate-400")}
                >
                  Communication
                </button>
                {confirmId === emp.id ? (
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-slate-400">Supprimer partout ?</span>
                    <button onClick={() => removeEmployee(emp.id)} className="text-xs font-bold text-rose-600">Oui</button>
                    <button onClick={() => setConfirmId(null)} className="text-xs text-slate-400">Annuler</button>
                  </div>
                ) : (
                  <button onClick={() => setConfirmId(emp.id)} className="text-slate-400"><Trash2 size={16} /></button>
                )}
              </div>
              {colorEditId === emp.id && (
                <div className="basis-full pt-2">{palette(emp.colorIdx % EMP_PALETTE.length, (i) => { saveEmployees(employees.map((e) => (e.id === emp.id ? { ...e, colorIdx: i } : e))); setColorEditId(null); })}</div>
              )}
            </div>
          );
        })}
        {employees.length === 0 && <div className="px-3 py-4 text-sm text-slate-400 text-center">Aucun employé pour l'instant.</div>}
      </div>

      <div className="flex items-center gap-2 mb-2">
        <span className="text-xs text-slate-400 shrink-0">Couleur</span>
        {palette(newColor !== null ? newColor : employees.length % EMP_PALETTE.length, setNewColor)}
      </div>
      <div className="flex gap-2">
        <input
          value={name}
          onChange={(e) => { setName(e.target.value); setError(""); }}
          onKeyDown={(e) => { if (e.key === "Enter") addEmployee(); }}
          placeholder="Nom de l'employé"
          className="flex-1 border border-slate-200 rounded-lg px-3 py-2 text-sm"
        />
        <button onClick={addEmployee} className="px-4 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm flex items-center gap-1">
          <Plus size={16} /> Ajouter
        </button>
      </div>
      {error && <div className="text-rose-600 text-xs mt-2">{error}</div>}

      <p className="text-xs text-slate-400 mt-4">
        Supprimer un employé le retire partout : sélecteur de profil, planning (créneaux, CP, cours), actions to do, communication, tâches récurrentes et règles. Les actions qui lui étaient attribuées passent à « Tout le monde ». Modifier un prénom met à jour tout l'historique.
      </p>

      <EventGroupsSection eventGroups={eventGroups} saveEventGroups={saveEventGroups} oswald={oswald} />

      <CommSettingsSection eventGroups={eventGroups} commDisabledTypes={commDisabledTypes} saveCommDisabledTypes={saveCommDisabledTypes} oswald={oswald} />

      <ImportPlanningSection employees={employees} oswald={oswald} />

      <ImportEventsSection eventEntries={eventEntries} saveEventEntries={saveEventEntries} eventGroups={eventGroups} oswald={oswald} />

      <DangerZone saveActions={saveActions} saveEventEntries={saveEventEntries} oswald={oswald} />
    </div>
  );
}

function rowsFromWorkbook(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, dateNF: "yyyy-mm-dd" });
  return rows.map((r) => r.map((c) => (c === undefined || c === null ? "" : String(c).trim())));
}

function parseTime(str) {
  if (!str) return null;
  const clean = str.trim().replace(/[hH]/, ":");
  const parts = clean.split(":");
  const h = parseInt(parts[0], 10);
  const m = parts[1] ? parseInt(parts[1], 10) : 0;
  if (isNaN(h)) return null;
  return h * 60 + (isNaN(m) ? 0 : m);
}

function WeeklyHoursInput({ value, onCommit }) {
  const [v, setV] = useState(String(value));
  useEffect(() => { setV(String(value)); }, [value]);
  function commit() {
    const n = Math.max(0, Math.min(80, Number(String(v).replace(",", ".")) || 0));
    setV(String(n));
    if (n !== value) onCommit(n);
  }
  return (
    <label className="flex items-center gap-1 text-xs text-slate-400" title="Heures par semaine">
      <input
        type="number"
        min="0"
        step="0.5"
        value={v}
        onChange={(e) => setV(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => { if (e.key === "Enter") e.currentTarget.blur(); }}
        className="w-14 border border-slate-200 rounded-lg px-1.5 py-1 text-sm text-slate-700 text-right"
      />
      h/sem
    </label>
  );
}

function parseDateCell(str) {
  if (!str) return null;
  const t = String(str).trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + "-" + m[2] + "-" + m[3];
  m = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/);
  if (m) {
    const y = m[3].length === 2 ? "20" + m[3] : m[3];
    return y + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0");
  }
  return null;
}

function ImportEventsSection({ eventEntries, saveEventEntries, eventGroups, oswald }) {
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState(null);
  const fileRef = useRef(null);

  function downloadExample() {
    const rows = [
      ["Date", "Type", "Libellé", "Heure", "Commentaire"],
      ["2026-11-14", "Tournoi FFT", "P250", "", "Messieurs"],
      ["2026-11-21", "Tournoi loisirs", "Americano", "", ""],
      ["2026-11-08", "Anniversaire", "Léo Martin", "15h", ""],
      ["2026-11-12", "Réservation", "Entreprise Dupont", "19h", "bar et sport"],
      ["2026-11-25", eventGroups[0] ? eventGroups[0].name : "Event", "Soirée de Noël", "", ""],
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Evenements");
    XLSX.writeFile(wb, "exemple-import-evenements.xlsx");
  }

  async function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    setBusy(true);
    setStatus(null);
    const rows = rowsFromWorkbook(await file.arrayBuffer());
    const norm = (x) => String(x || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
    const header = (rows[0] || []).map(norm);
    const col = (pre) => header.findIndex((h) => h.startsWith(pre));
    const idx = { date: col("date"), type: col("type"), label: col("lib"), time: col("heure"), comment: col("comm") };
    const warnings = [];
    const added = [];
    const existingKeys = new Set(eventEntries.map((x) => x.date + "|" + summarizeEntry(x)));
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.every((c) => !c)) continue;
      const date = parseDateCell(r[idx.date]);
      if (!date) { warnings.push("Ligne " + (i + 1) + " : date invalide (\"" + (r[idx.date] || "") + "\")"); continue; }
      const type = norm(r[idx.type]);
      const label = idx.label >= 0 ? r[idx.label] || "" : "";
      const time = idx.time >= 0 ? r[idx.time] || "" : "";
      const comment = idx.comment >= 0 ? r[idx.comment] || "" : "";
      let entry;
      if (type.startsWith("anniv")) {
        const parts = label.split(/\s+/).filter(Boolean);
        entry = { kind: "anniversaire", firstName: parts[0] || "", lastName: parts.slice(1).join(" "), slot: time };
      } else if (type.startsWith("reserv")) {
        const c = norm(comment);
        entry = { kind: "reservation", forWhom: label, isBar: c.includes("bar"), isSport: c.includes("sport"), time };
      } else if (type.includes("fft")) {
        entry = { kind: "tournoi", subtype: "fft", level: label, comment };
      } else if (type.startsWith("tournoi")) {
        entry = { kind: "tournoi", subtype: "loisirs", loisirsType: label || "Autres", comment };
      } else if (r[idx.type]) {
        const g = eventGroups.find((x) => norm(x.name) === type);
        entry = { kind: "simple", category: g ? g.name : r[idx.type], comment: [label, comment].filter(Boolean).join(" — ") };
      } else {
        warnings.push("Ligne " + (i + 1) + " : type manquant");
        continue;
      }
      entry = { id: "evt-imp-" + Date.now() + "-" + i, date, createdBy: "Import", createdTs: Date.now(), ...entry };
      const key = entry.date + "|" + summarizeEntry(entry);
      if (existingKeys.has(key)) { warnings.push("Ligne " + (i + 1) + " : déjà présent, ignoré"); continue; }
      existingKeys.add(key);
      added.push(entry);
    }
    if (added.length) await saveEventEntries([...eventEntries, ...added]);
    setBusy(false);
    setStatus({ count: added.length, warnings });
    if (fileRef.current) fileRef.current.value = "";
  }

  return (
    <div className="mt-6 pt-4 border-t border-slate-200">
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Importer des évènements</div>
      <p className="text-xs text-slate-400 mb-3">
        Fichier Excel (.xlsx), première feuille, colonnes : Date (AAAA-MM-JJ ou JJ/MM/AAAA), Type (Anniversaire, Réservation, Tournoi FFT, Tournoi loisirs, ou un groupe d'évènements), Libellé, Heure (optionnel), Commentaire (optionnel). Les évènements s'ajoutent à ceux déjà présents.
      </p>
      <div className="flex flex-wrap items-center gap-3">
        <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={handleFile} disabled={busy} className="text-sm" />
        <button onClick={downloadExample} className="text-xs font-semibold text-emerald-700 border border-emerald-200 rounded-lg px-3 py-1.5">Télécharger un exemple</button>
      </div>
      {busy && <div className="text-xs text-slate-400 mt-2">Import en cours…</div>}
      {status && (
        <div className="mt-3 text-sm">
          <div className="text-emerald-700 font-semibold">{status.count} évènement{status.count > 1 ? "s" : ""} importé{status.count > 1 ? "s" : ""}.</div>
          {status.warnings.length > 0 && (
            <div className="mt-2 bg-amber-50 border border-amber-100 rounded-lg p-2 text-xs text-amber-700 space-y-0.5">
              {status.warnings.map((w, i) => <div key={i}>{w}</div>)}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function CommSettingsSection({ eventGroups, commDisabledTypes, saveCommDisabledTypes, oswald }) {
  const allTypeKeys = ["anniversaire", "reservation", "tournoi_fft", "tournoi_loisirs", ...eventGroups.map((g) => g.name)];
  const disabled = commDisabledTypes || [];

  async function toggle(key) {
    const next = disabled.includes(key) ? disabled.filter((k) => k !== key) : [...disabled, key];
    await saveCommDisabledTypes(next);
  }

  return (
    <div className="mt-6 pt-4 border-t border-slate-200">
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Communication</div>
      <p className="text-xs text-slate-400 mb-3">
        Choisissez quels types d'évènements peuvent être sélectionnés en créant une communication dans l'onglet Communication.
      </p>
      <div className="flex flex-wrap gap-1.5">
        {allTypeKeys.map((key) => {
          const isOn = !disabled.includes(key);
          return (
            <button
              key={key}
              onClick={() => toggle(key)}
              className={"text-xs font-semibold rounded-full px-2.5 py-1 border " + (isOn ? "bg-emerald-600 text-white border-emerald-600" : "border-slate-200 text-slate-400")}
            >
              {commTypeKeyLabel(key)}
            </button>
          );
        })}
      </div>
    </div>
  );
}

function EventGroupsSection({ eventGroups, saveEventGroups, oswald }) {
  const [name, setName] = useState("");
  const [editingId, setEditingId] = useState(null);
  const [editValue, setEditValue] = useState("");
  const [confirmId, setConfirmId] = useState(null);

  async function addGroup() {
    const trimmed = name.trim();
    if (!trimmed) return;
    if (eventGroups.some((g) => g.name.toLowerCase() === trimmed.toLowerCase())) return;
    await saveEventGroups([...eventGroups, { id: "eg-" + Date.now(), name: trimmed }]);
    setName("");
  }
  async function renameGroup(id) {
    const trimmed = editValue.trim();
    if (!trimmed) { setEditingId(null); return; }
    await saveEventGroups(eventGroups.map((g) => (g.id === id ? { ...g, name: trimmed } : g)));
    setEditingId(null);
  }
  async function removeGroup(id) {
    await saveEventGroups(eventGroups.filter((g) => g.id !== id));
    setConfirmId(null);
  }

  return (
    <div className="mt-6 pt-4 border-t border-slate-200">
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Groupes d'évènements</div>
      <p className="text-xs text-slate-400 mb-3">
        Ces groupes sont proposés lors de l'ajout d'un évènement (Event, Tournoi, Actualité...) dans l'onglet Événement.
      </p>
      <div className="bg-white rounded-xl border border-slate-200 divide-y divide-slate-100 mb-3">
        {eventGroups.map((g) => (
          <div key={g.id} className="flex items-center justify-between px-3 py-2.5">
            {editingId === g.id ? (
              <input
                autoFocus
                value={editValue}
                onChange={(e) => setEditValue(e.target.value)}
                onBlur={() => renameGroup(g.id)}
                onKeyDown={(e) => { if (e.key === "Enter") renameGroup(g.id); }}
                className="flex-1 border border-slate-200 rounded px-2 py-1 text-sm mr-2"
              />
            ) : (
              <span className="text-sm font-semibold text-slate-700">{g.name}</span>
            )}
            <div className="flex items-center gap-2 shrink-0">
              {editingId !== g.id && (
                <button onClick={() => { setEditingId(g.id); setEditValue(g.name); }} className="text-slate-400">
                  <Pencil size={14} />
                </button>
              )}
              {confirmId === g.id ? (
                <>
                  <button onClick={() => removeGroup(g.id)} className="text-xs font-bold text-rose-600">Oui</button>
                  <button onClick={() => setConfirmId(null)} className="text-xs text-slate-400">Annuler</button>
                </>
              ) : (
                <button onClick={() => setConfirmId(g.id)} className="text-slate-400"><Trash2 size={14} /></button>
              )}
            </div>
          </div>
        ))}
        {eventGroups.length === 0 && <div className="px-3 py-4 text-sm text-slate-400 text-center">Aucun groupe.</div>}
      </div>
      <div className="flex gap-2">
        <input
          value={name}
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => { if (e.key === "Enter") addGroup(); }}
          placeholder="Nom du groupe"
          className="flex-1 border border-slate-200 rounded-lg px-3 py-2 text-sm"
        />
        <button onClick={addGroup} className="px-4 py-2 rounded-lg bg-emerald-600 text-white font-bold text-sm flex items-center gap-1">
          <Plus size={16} /> Ajouter
        </button>
      </div>
    </div>
  );
}

function ImportPlanningSection({ employees, oswald }) {
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState(null);
  const fileRef = useRef(null);

  function downloadExample() {
    const mon = mondayOf(new Date());
    const names = employees.length ? employees.map((e) => e.name) : ["Prénom"];
    const rows = [["Date", "Employé", "Début", "Fin", "Commentaire"]];
    names.slice(0, 3).forEach((n, i) => {
      rows.push([isoDate(addDays(mon, i)), n, "09:00", "17:00", i === 0 ? "Ouverture" : ""]);
      rows.push([isoDate(addDays(mon, i + 1)), n, "14:00", "22:00", ""]);
    });
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Planning");
    XLSX.writeFile(wb, "exemple-import-planning.xlsx");
  }

  async function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    setBusy(true);
    setStatus(null);

    const buffer = await file.arrayBuffer();
    const rows = rowsFromWorkbook(buffer);
    const normalize = (s) => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
    const header = (rows[0] || []).map((h) => normalize(h));
    const idx = {
      date: header.findIndex((h) => h.startsWith("date")),
      employee: header.findIndex((h) => h.startsWith("employ")),
      start: header.findIndex((h) => h.startsWith("debut")),
      end: header.findIndex((h) => h.startsWith("fin")),
      comment: header.findIndex((h) => h.startsWith("comm")),
    };

    const warnings = [];
    const byWeek = {};
    let count = 0;

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.every((c) => !c)) continue;

      const dateStr = r[idx.date];
      const empName = r[idx.employee];
      const startStr = r[idx.start];
      const endStr = r[idx.end];
      const comment = idx.comment >= 0 ? r[idx.comment] || "" : "";

      const date = new Date(dateStr);
      if (!dateStr || isNaN(date.getTime())) {
        warnings.push(`Ligne ${i + 1} : date invalide ("${dateStr}")`);
        continue;
      }

      const emp = employees.find((e) => e.name.toLowerCase() === (empName || "").trim().toLowerCase());
      if (!emp) {
        warnings.push(`Ligne ${i + 1} : employé inconnu ("${empName}")`);
        continue;
      }

      const start = parseTime(startStr);
      const end = parseTime(endStr);
      if (start == null || end == null || end <= start) {
        warnings.push(`Ligne ${i + 1} : heures invalides ("${startStr}" - "${endStr}")`);
        continue;
      }

      const monday = mondayOf(date);
      const weekKey = isoDate(monday);
      const dayIndex = (date.getDay() + 6) % 7;

      if (!byWeek[weekKey]) byWeek[weekKey] = [];
      byWeek[weekKey].push({
        id: "imp-" + Date.now() + "-" + Math.random().toString(36).slice(2, 8),
        day: dayIndex,
        employee: emp.name,
        start,
        end,
        comment,
      });
      count++;
    }

    for (const weekKey of Object.keys(byWeek)) {
      const existing = (await storageGet("planning:" + weekKey, [])) || [];
      await storageSet("planning:" + weekKey, [...existing, ...byWeek[weekKey]]);
    }

    setBusy(false);
    setStatus({ count, warnings });
    if (fileRef.current) fileRef.current.value = "";
  }

  return (
    <div className="mt-6 pt-4 border-t border-slate-200">
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Importer un planning</div>
      <p className="text-xs text-slate-400 mb-3">
        Fichier Excel (.xlsx) avec les colonnes : Date (AAAA-MM-JJ), Employé, Début (HH:MM), Fin (HH:MM), Commentaire (optionnel), sur la première feuille. Les créneaux importés s'ajoutent à ceux déjà présents, sans rien effacer.
      </p>
      <div className="flex flex-wrap items-center gap-3">
        <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={handleFile} disabled={busy} className="text-sm" />
        <button onClick={downloadExample} className="text-xs font-semibold text-emerald-700 border border-emerald-200 rounded-lg px-3 py-1.5">Télécharger un exemple</button>
      </div>
      {busy && <div className="text-xs text-slate-400 mt-2">Import en cours…</div>}
      {status && (
        <div className="mt-3 text-sm">
          <div className="text-emerald-700 font-semibold">
            {status.count} créneau{status.count > 1 ? "x" : ""} importé{status.count > 1 ? "s" : ""}.
          </div>
          {status.warnings.length > 0 && (
            <div className="mt-2 bg-amber-50 border border-amber-100 rounded-lg p-2 text-xs text-amber-700 space-y-0.5">
              {status.warnings.map((w, i) => (
                <div key={i}>{w}</div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
/* ---------------- ZONE DANGEREUSE ---------------- */

function DangerZone({ saveActions, saveEventEntries, oswald }) {
  async function clearPlanning() {
    await storageDeleteByPrefix("planning:");
    await storageDeleteByPrefix("events:");
  }
  async function clearEvents() {
    await saveEventEntries([]);
  }
  async function clearActions() {
    await saveActions([]);
  }

  return (
    <div className="mt-6 pt-4 border-t border-slate-200">
      <div className="font-bold text-rose-700 mb-1" style={oswald}>Zone dangereuse</div>
      <p className="text-xs text-slate-400 mb-3">
        Ces actions sont irréversibles et demandent une double confirmation.
      </p>
      <DangerButton
        label="Effacer tout le planning"
        description="Tous les créneaux et notes du planning seront supprimés, pour toutes les semaines."
        onConfirm={clearPlanning}
      />
      <DangerButton
        label="Effacer tous les évènements"
        description="Tous les anniversaires, réservations et tournois de l'onglet Événement seront supprimés."
        onConfirm={clearEvents}
      />
      <DangerButton
        label="Effacer toutes les actions"
        description="Toutes les actions de l'onglet To do seront supprimées (les projets ne sont pas touchés)."
        onConfirm={clearActions}
      />
    </div>
  );
}

function DangerButton({ label, description, onConfirm }) {
  const [step, setStep] = useState(0);
  const [done, setDone] = useState(false);

  async function handleFinalConfirm() {
    await onConfirm();
    setStep(0);
    setDone(true);
    setTimeout(() => setDone(false), 3000);
  }

  if (step === 0) {
    return (
      <div className="mb-2">
        <button onClick={() => setStep(1)} className="w-full py-2 rounded-lg border border-rose-200 text-rose-600 text-sm font-semibold">
          {label}
        </button>
        {done && <div className="text-xs text-emerald-600 mt-1">Effacé.</div>}
      </div>
    );
  }
  if (step === 1) {
    return (
      <div className="mb-2 bg-rose-50 border border-rose-200 rounded-lg p-3">
        <div className="text-sm text-rose-700 font-semibold mb-2">{description}</div>
        <div className="flex gap-2">
          <button onClick={() => setStep(0)} className="flex-1 py-1.5 rounded-lg border border-slate-200 text-slate-600 text-xs font-semibold">
            Annuler
          </button>
          <button onClick={() => setStep(2)} className="flex-1 py-1.5 rounded-lg bg-rose-500 text-white text-xs font-semibold">
            Continuer
          </button>
        </div>
      </div>
    );
  }
  return (
    <div className="mb-2 bg-rose-50 border border-rose-300 rounded-lg p-3">
      <div className="text-sm text-rose-800 font-bold mb-2">Vraiment sûr ? Toutes les données seront définitivement perdues.</div>
      <div className="flex gap-2">
        <button onClick={() => setStep(0)} className="flex-1 py-1.5 rounded-lg border border-slate-200 text-slate-600 text-xs font-semibold">
          Annuler
        </button>
        <button onClick={handleFinalConfirm} className="flex-1 py-1.5 rounded-lg bg-rose-600 text-white text-xs font-bold">
          Oui, tout effacer
        </button>
      </div>
    </div>
  );
}

/* ---------------- NOTE ---------------- */

function NotesTab({ profile, notes, saveNotes, oswald }) {
  const [text, setText] = useState("");

  async function addNote() {
    const trimmed = text.trim();
    if (!trimmed) return;
    const note = { id: "note-" + Date.now(), text: trimmed, author: profile.name, createdTs: Date.now() };
    await saveNotes([note, ...notes]);
    setText("");
  }
  async function deleteNote(id) {
    await saveNotes(notes.filter((n) => n.id !== id));
  }

  const sorted = [...notes].sort((a, b) => b.createdTs - a.createdTs);

  return (
    <div>
      <div className="font-bold text-emerald-900 mb-1" style={oswald}>Note</div>
      <p className="text-xs text-slate-400 mb-3">Un pense-bête partagé, visible par tous.</p>

      <textarea
        value={text}
        onChange={(e) => setText(e.target.value)}
        rows={2}
        placeholder="Écrire une note pour tout le monde..."
        className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm mb-2"
      />
      <button onClick={addNote} className="mb-4 text-xs font-semibold text-white bg-emerald-600 rounded-lg px-3 py-1.5 flex items-center gap-1">
        <Plus size={14} /> Ajouter une note
      </button>

      {sorted.length === 0 ? (
        <div className="text-center text-slate-400 py-10">Aucune note pour l'instant.</div>
      ) : (
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 divide-y divide-slate-100">
          {sorted.map((n) => (
            <div key={n.id} className="px-3 py-2.5 flex items-start justify-between gap-2">
              <div className="min-w-0">
                <div className="text-sm text-slate-700 whitespace-pre-line">{n.text}</div>
                <div className="text-xs text-slate-400 mt-1">
                  {n.author} · {new Date(n.createdTs).toLocaleDateString("fr-FR")} à {new Date(n.createdTs).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}
                </div>
              </div>
              <button onClick={() => deleteNote(n.id)} className="text-slate-400 shrink-0"><Trash2 size={14} /></button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

/* ---------------- TOURNOI ---------------- */

function TournoiTab() {
  const [h, setH] = useState(900);
  const [available, setAvailable] = useState(true);
  useEffect(() => {
    fetch("/tournoi.html", { method: "HEAD" })
      .then((r) => setAvailable(r.ok))
      .catch(() => setAvailable(false));
  }, []);
  useEffect(() => {
    function onMsg(e) {
      if (e.origin !== window.location.origin) return;
      if (e.data && e.data.type === "tournoi-height" && typeof e.data.h === "number") {
        setH(Math.max(600, Math.ceil(e.data.h) + 4));
      }
    }
    window.addEventListener("message", onMsg);
    return () => window.removeEventListener("message", onMsg);
  }, []);
  if (!available) {
    return (
      <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-8 text-center text-slate-500 text-sm">
        L'onglet Tournoi n'est disponible que sur l'application déployée (ton lien Vercel) — pas dans cet aperçu.
      </div>
    );
  }
  return (
    <div style={{ width: "min(97vw, 2000px)", position: "relative", left: "50%", transform: "translateX(-50%)" }}>
      <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
        <iframe src="/tournoi.html" title="Tournoi padel" scrolling="no" allow="downloads; fullscreen" allowFullScreen style={{ width: "100%", height: h + "px", border: "none", display: "block" }} />
      </div>
    </div>
  );
}
