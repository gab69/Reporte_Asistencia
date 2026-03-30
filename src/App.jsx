import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import {
  Upload,
  FileSpreadsheet,
  Search,
  Play,
  TerminalSquare,
  CheckCircle2,
  AlertCircle,
  Loader2,
} from "lucide-react";
import "./index.css";

export default function App() {
  // ============================================================
  // BASE INTERNA DE HORARIOS
  // ============================================================
  const baseHorariosRaw = [
    { ID: "2", Nombre: "SuperAdmin2", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "11", Nombre: "Solanch", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "73031441", Nombre: "JOSEPH CONDOR", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "71042559", Nombre: "ANTHONY CARHUACHIN", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "74443515", Nombre: "ADRIAN CORDOVA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "71313113", Nombre: "VICTOR MERGE", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "75458129", Nombre: "JOSFEL ROSALES", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "46151596", Nombre: "FRANZ AGUILAR", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "46883429", Nombre: "ELI CARDENAS", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "71728670", Nombre: "EDSON ATANACIO", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "70107493", Nombre: "DICK ROJAS", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "72101803", Nombre: "DENIS FLORES", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "43698289", Nombre: "LUIS ALVA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "77382478", Nombre: "JEHANPIER BARRANZUELA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "75600158", Nombre: "LUIS SIMEON", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "70614001", Nombre: "MANUEL ARIZA", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "74536818", Nombre: "JHELEN TOVAR", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "75163923", Nombre: "NICOL MANRIQUE", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "46243042", Nombre: "RAUL CHIUYARY", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "71697331", Nombre: "VICTOR AGUIRRE", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },
    { ID: "71471204", Nombre: "SHEILA ARIAS", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "70416846", Nombre: "YOSHIMAR BARJA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "46760594", Nombre: "FIORELA ESTRELLA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "47494684", Nombre: "JHOSEP GUILLEN", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "76421495", Nombre: "KELY GUERRA", Horario_Entrada: "08:05", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "17:30" },

    { ID: "70253605", Nombre: "LIZETH DE LA CRUZ", Horario_Entrada: "09:00", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "19:00" },
    { ID: "72156294", Nombre: "JOSE LUNA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
    { ID: "71857989", Nombre: "NAZIRA COMUN", Horario_Entrada: "09:00", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "71971670", Nombre: "LUIS VASQUEZ", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "72212795", Nombre: "GIANMARCO QUISPE", Horario_Entrada: "09:00", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "73208871", Nombre: "JHAN INGA", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "76822624", Nombre: "GIORDAN ALPAS", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "72208610", Nombre: "YADHIRA NOHELI", Horario_Entrada: "09:00", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "70839808", Nombre: "JHOE CASTILLO", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "72671629", Nombre: "LIZANDRARAMOS", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "77502875", Nombre: "YESICA QUISPE", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "71498230", Nombre: "LUIS AGUILAR", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "70986979", Nombre: "CRISTHIAN GABRIEL", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "47074115", Nombre: "KENYO BARJA", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "75025584", Nombre: "PAMELA ROJAS", Horario_Entrada: "09:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "46196219", Nombre: "CARLOS CAMI", Horario_Entrada: "09:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "72245553", Nombre: "SILVIA ARROYO", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "70328768", Nombre: "GISELA YARANGA", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "76602438", Nombre: "CESAR BARRETO", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "61566969", Nombre: "DAVID RICRA", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "72110454", Nombre: "GIAN TORRES", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },
    { ID: "76156940", Nombre: "ANGELY ROSARIO", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "75177310", Nombre: "JERSON CAMARENA", Horario_Entrada: "08:35", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "41171057", Nombre: "MICHAEL ARCOS", Horario_Entrada: "09:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "18:00" },
    { ID: "76411453", Nombre: "ELIAS VILCAPOMA", Horario_Entrada: "08:05", Horario_M2: "13:00", Horario_M3: "14:00", Horario_M4: "17:30" },



  { ID: "41386744", Nombre: "ANA MARIA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "71242120", Nombre: "CARLA INGAROCA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "20050927", Nombre: "ROLANDO PORRAS", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "2", Nombre: "SUPERADMIN2", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70343958", Nombre: "JAZMIN SILLO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "77332278", Nombre: "RODRIGO CEVALLOS", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "74874410", Nombre: "CHISTIAN VILLANES", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "62290870", Nombre: "CARLOS MATUSAKI", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "43990576", Nombre: "ANYELA ORDONEZ", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "42802310", Nombre: "CARLO LIMAYLLA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "20064430", Nombre: "MARCOS MELGAR", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "71384352", Nombre: "MILAGROS LANDEO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "44196188", Nombre: "MILAGROS QUISPE", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "72208610", Nombre: "YADHIRA NOHELI", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "1", Nombre: "ABDIAN", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "4", Nombre: "JOSEPH", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "46243042", Nombre: "RAUL CHIUYARY", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "60905562", Nombre: "FRANZ SOTO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "45772372", Nombre: "YUDITZA HUARANGA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "71774361", Nombre: "ABDIAN BORDA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "45154205", Nombre: "NELSON LUNA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "72838378", Nombre: "CHRISTIAN FLORES", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70328768", Nombre: "GISELA YARANGA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "46883011", Nombre: "GABRIELA FLORES", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "46196219", Nombre: "CARLOS CAMI", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "72156294", Nombre: "JOSE LUNA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70839808", Nombre: "JHOE CASTILLO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70498043", Nombre: "ALEJANDRO DIAZ", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "76017650", Nombre: "ANTHONY AVILA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "71717114", Nombre: "KEVIN HURTADO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "75177310", Nombre: "JERSON CAMARENA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "43698289", Nombre: "LUIS ALVA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70077762", Nombre: "OMAR TAPIA", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "3", Nombre: "ADMIN", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70816616", Nombre: "DAVID NAVARRO", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" },
  { ID: "70853614", Nombre: "SAHID ESPIRITU", Horario_Entrada: "08:35", Horario_M2: "13:30", Horario_M3: "14:30", Horario_M4: "18:00" }
  ];

  const DNIS_EXCEPCION_RESTAR_10 = new Set(["12345678", "87654321"]);

  // ============================================================
  // ESTADOS
  // ============================================================
  const [fileName, setFileName] = useState("");
  const [workbook, setWorkbook] = useState(null);
  const [sheetNames, setSheetNames] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState("");
  const [logs, setLogs] = useState([]);
  const [status, setStatus] = useState("Sistema listo para cargar archivo.");
  const [isProcessing, setIsProcessing] = useState(false);

  const baseHorarios = useMemo(() => prepararBaseHorarios(baseHorariosRaw), []);

  // ============================================================
  // HELPERS
  // ============================================================
  const addLog = (msg) => setLogs((prev) => [...prev, msg]);
  const clearLogs = () => setLogs([]);

  function limpiar(x) {
    if (x === null || x === undefined) return "";
    return String(x).trim();
  }

  function normalizarNombre(nombre) {
    return limpiar(nombre)
      .toUpperCase()
      .replace(/,/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function normalizarHora(h) {
    h = limpiar(h);
    if (!h) return "";
    const match = h.match(/^(\d{1,2}):(\d{2})$/);
    if (match) {
      const hh = String(parseInt(match[1], 10)).padStart(2, "0");
      return `${hh}:${match[2]}`;
    }
    return h;
  }

  function extraerHoras(texto) {
    texto = limpiar(texto);
    if (!texto) return [];
    const horas = texto.match(/\d{1,2}:\d{2}/g) || [];
    return horas.map(normalizarHora);
  }

  function horaAMinutos(h) {
    h = normalizarHora(h);
    if (!h) return null;
    const [hh, mm] = h.split(":").map(Number);
    if (isNaN(hh) || isNaN(mm)) return null;
    return hh * 60 + mm;
  }

  function minutosAHora(mins) {
    if (mins === null || mins === undefined || isNaN(mins)) return "";
    mins = ((mins % 1440) + 1440) % 1440;
    const hh = String(Math.floor(mins / 60)).padStart(2, "0");
    const mm = String(mins % 60).padStart(2, "0");
    return `${hh}:${mm}`;
  }

  function restarMinutosHora(horaStr, minutos) {
    if (!horaStr) return horaStr;
    const total = horaAMinutos(horaStr);
    if (total === null) return horaStr;
    return minutosAHora(total - minutos);
  }

  function diferenciaMinutos(real, esperado) {
    if (!real || !esperado) return null;
    const r = horaAMinutos(real);
    const e = horaAMinutos(esperado);
    if (r === null || e === null) return null;
    return r - e;
  }

  function soloTardanza(real, esperado) {
    const d = diferenciaMinutos(real, esperado);
    if (d === null) return 0;
    return Math.max(d, 0);
  }

  function excesoAlmuerzo(h1, h2, tolerancia = 60) {
    if (!h1 || !h2) return 0;
    const m1 = horaAMinutos(h1);
    const m2 = horaAMinutos(h2);
    if (m1 === null || m2 === null) return 0;
    return Math.max(m2 - m1 - tolerancia, 0);
  }

  function prepararBaseHorarios(dfBase) {
    return dfBase.map((row) => ({
      ...row,
      ID: limpiar(row.ID),
      Nombre: normalizarNombre(row.Nombre),
      Horario_Entrada: normalizarHora(row.Horario_Entrada),
      Horario_M2: normalizarHora(row.Horario_M2),
      Horario_M3: normalizarHora(row.Horario_M3),
      Horario_M4: normalizarHora(row.Horario_M4),
    }));
  }

  // ============================================================
  // DETECCIÓN
  // ============================================================
  function detectarFilaDias(data) {
    for (let i = 0; i < data.length; i++) {
      const fila = (data[i] || []).map(limpiar);
      const nums = fila
        .filter((x) => /^\d+$/.test(x))
        .map((x) => parseInt(x, 10))
        .filter((n) => n >= 1 && n <= 31);

      if (nums.length >= 10) return i;
    }
    return null;
  }

  function detectarColumnasDias(data, filaDias) {
    const columnas = {};
    const fila = data[filaDias] || [];
    fila.forEach((val, c) => {
      const v = limpiar(val);
      if (/^\d+$/.test(v)) {
        const dia = parseInt(v, 10);
        if (dia >= 1 && dia <= 31) columnas[dia] = c;
      }
    });
    return columnas;
  }

  function detectarBloquesEmpleados(data) {
    const empleados = [];

    for (let i = 0; i < data.length; i++) {
      const fila = (data[i] || []).map(limpiar);
      const filaJoin = fila.join(" ");

      if (
        (filaJoin.includes("ID:") || fila.includes("ID:")) &&
        (filaJoin.includes("Nombre:") || fila.some((x) => x.includes("Nombre")))
      ) {
        let empID = null;
        let nombre = null;
        let departamento = null;

        for (let j = 0; j < fila.length; j++) {
          if (fila[j] === "ID:") {
            for (let k = j + 1; k < Math.min(j + 6, fila.length); k++) {
              if (limpiar(fila[k]) !== "") {
                empID = limpiar(fila[k]);
                break;
              }
            }
            break;
          }
        }

        for (let j = 0; j < fila.length; j++) {
          if (fila[j].includes("Nombre")) {
            for (let k = j + 1; k < Math.min(j + 8, fila.length); k++) {
              if (limpiar(fila[k]) !== "") {
                nombre = limpiar(fila[k]);
                break;
              }
            }
            break;
          }
        }

        for (let j = 0; j < fila.length; j++) {
          if (fila[j].includes("Departamento") || fila[j].includes("Departame")) {
            for (let k = j + 1; k < Math.min(j + 8, fila.length); k++) {
              if (limpiar(fila[k]) !== "") {
                departamento = limpiar(fila[k]);
                break;
              }
            }
            break;
          }
        }

        if (empID && /^\d+$/.test(empID)) {
          empleados.push({
            fila_header: i,
            fila_marcacion: i + 1,
            ID: empID,
            Nombre: nombre || "",
            Departamento: departamento || "",
          });
        }
      }
    }

    const seen = new Set();
    return empleados.filter((e) => {
      if (seen.has(e.ID)) return false;
      seen.add(e.ID);
      return true;
    });
  }

  function extraerAsistencia(data, empleados, columnasDias) {
    const registros = [];

    for (const emp of empleados) {
      const filaMarc = parseInt(emp.fila_marcacion, 10);
      if (filaMarc >= data.length) continue;

      const filaMarcaciones = data[filaMarc] || [];

      for (const diaStr of Object.keys(columnasDias)) {
        const dia = parseInt(diaStr, 10);
        const col = columnasDias[dia];
        const valor = filaMarcaciones[col];
        const horas = extraerHoras(valor);

        registros.push({
          ID: limpiar(emp.ID),
          Nombre: normalizarNombre(emp.Nombre),
          Departamento: limpiar(emp.Departamento),
          Dia: dia,
          Marcacion_1: horas[0] || null,
          Marcacion_2: horas[1] || null,
          Marcacion_3: horas[2] || null,
          Marcacion_4: horas[3] || null,
        });
      }
    }

    return registros;
  }

  function aplicarExcepcionesMarcaciones(rows) {
    return rows.map((row) => {
      if (DNIS_EXCEPCION_RESTAR_10.has(String(row.ID))) {
        return {
          ...row,
          Marcacion_1: restarMinutosHora(row.Marcacion_1, 10),
          Marcacion_3: restarMinutosHora(row.Marcacion_3, 10),
        };
      }
      return row;
    });
  }

  function mergeHorarios(asistencia, base) {
    const mapa = new Map();
    base.forEach((r) => mapa.set(`${r.ID}__${r.Nombre}`, r));

    return asistencia.map((row) => {
      const key = `${row.ID}__${row.Nombre}`;
      const horario = mapa.get(key);

      return {
        ...row,
        Horario_Entrada: horario?.Horario_Entrada || "08:00",
        Horario_M2: horario?.Horario_M2 || "13:00",
        Horario_M3: horario?.Horario_M3 || "14:00",
        Horario_M4: horario?.Horario_M4 || "18:00",
      };
    });
  }

  // ============================================================
  // EXCEL PROFESIONAL
  // ============================================================
  function applyCellStyle(ws, range, styleEven = false) {
    for (let R = 1; R <= range.e.r; R++) {
      for (let C = 0; C <= range.e.c; C++) {
        const ref = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[ref]) continue;

        ws[ref].s = {
          font: { name: "Calibri", sz: 11, color: { rgb: "1F2937" } },
          fill: {
            fgColor: { rgb: styleEven && R % 2 === 0 ? "F8FAFC" : "FFFFFF" },
          },
          alignment: { vertical: "center", horizontal: "center", wrapText: true },
          border: {
            top: { style: "thin", color: { rgb: "E5E7EB" } },
            bottom: { style: "thin", color: { rgb: "E5E7EB" } },
            left: { style: "thin", color: { rgb: "E5E7EB" } },
            right: { style: "thin", color: { rgb: "E5E7EB" } },
          },
        };
      }
    }
  }

  function aplicarEstilosCabecera(ws, headers) {
    headers.forEach((_, index) => {
      const cellRef = XLSX.utils.encode_cell({ r: 0, c: index });
      if (!ws[cellRef]) return;

      ws[cellRef].s = {
        font: { bold: true, color: { rgb: "FFFFFF" }, sz: 12, name: "Calibri" },
        fill: { fgColor: { rgb: "0F172A" } },
        alignment: { horizontal: "center", vertical: "center", wrapText: true },
        border: {
          top: { style: "thin", color: { rgb: "CBD5E1" } },
          bottom: { style: "thin", color: { rgb: "CBD5E1" } },
          left: { style: "thin", color: { rgb: "CBD5E1" } },
          right: { style: "thin", color: { rgb: "CBD5E1" } },
        },
      };
    });
  }

  function autoAjustarColumnas(ws) {
    const range = XLSX.utils.decode_range(ws["!ref"]);
    const colWidths = [];

    for (let C = range.s.c; C <= range.e.c; ++C) {
      let maxLen = 12;
      for (let R = range.s.r; R <= range.e.r; ++R) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
        const cell = ws[cellAddress];
        if (cell && cell.v !== undefined && cell.v !== null) {
          maxLen = Math.max(maxLen, String(cell.v).length + 2);
        }
      }
      colWidths.push({ wch: Math.min(maxLen, 28) });
    }

    ws["!cols"] = colWidths;
  }

  function darEstiloHoja(ws, data) {
    if (!data.length) return;
    const headers = Object.keys(data[0]);
    const range = XLSX.utils.decode_range(ws["!ref"]);

    aplicarEstilosCabecera(ws, headers);
    applyCellStyle(ws, range, true);
    autoAjustarColumnas(ws);

    ws["!autofilter"] = { ref: ws["!ref"] };
    ws["!freeze"] = { xSplit: 0, ySplit: 1 };
  }

  // ============================================================
  // ARCHIVO
  // ============================================================
  const handleFileChange = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    clearLogs();
    setWorkbook(null);

    try {
      addLog("📤 Cargando archivo Excel...");
      const data = await file.arrayBuffer();
      const wb = XLSX.read(data, { type: "array" });

      setWorkbook(wb);
      setSheetNames(wb.SheetNames);
      setSelectedSheet(wb.SheetNames[0] || "");
      setFileName(file.name);
      setStatus(`Archivo cargado correctamente: ${file.name}`);

      addLog(`✅ Archivo cargado: ${file.name}`);
      addLog(`📄 Hojas detectadas: ${wb.SheetNames.join(", ")}`);
    } catch (error) {
      console.error(error);
      setStatus("Error al leer archivo");
      addLog(`❌ Error al leer archivo: ${error.message}`);
    }
  };

  function getSheetData(sheetName) {
    if (!workbook || !sheetName) return [];
    const sheet = workbook.Sheets[sheetName];
    return XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      defval: "",
      raw: false,
    });
  }

  const procesarArchivo = async () => {
    clearLogs();

    if (!workbook || !selectedSheet) {
      addLog("❌ Primero carga un archivo y selecciona una hoja.");
      return;
    }

    setIsProcessing(true);

    try {
      addLog("📂 Leyendo hoja seleccionada...");
      const data = getSheetData(selectedSheet);

      addLog("🔍 Detectando fila de días...");
      const filaDias = detectarFilaDias(data);
      if (filaDias === null) {
        addLog("❌ No se pudo detectar la fila de días.");
        return;
      }

      const columnasDias = detectarColumnasDias(data, filaDias);
      if (!Object.keys(columnasDias).length) {
        addLog("❌ No se detectaron columnas de días.");
        return;
      }

      addLog("👥 Detectando empleados...");
      const empleados = detectarBloquesEmpleados(data).map((e) => ({
        ...e,
        ID: limpiar(e.ID),
        Nombre: normalizarNombre(e.Nombre),
      }));

      if (!empleados.length) {
        addLog("❌ No se detectaron empleados.");
        return;
      }

      addLog(`✅ Empleados detectados: ${empleados.length}`);
      addLog("⏱ Extrayendo marcaciones...");
      let asistencia = extraerAsistencia(data, empleados, columnasDias);

      asistencia = aplicarExcepcionesMarcaciones(asistencia);

      addLog("🗂 Vinculando horarios internos...");
      asistencia = mergeHorarios(asistencia, baseHorarios);

      addLog("🧮 Calculando métricas...");
      asistencia = asistencia.map((row) => {
        const difM2 = diferenciaMinutos(row.Marcacion_2, row.Horario_M2);
        const difM4 = diferenciaMinutos(row.Marcacion_4, row.Horario_M4);
        const tardanza = soloTardanza(row.Marcacion_1, row.Horario_Entrada);
        const almuerzo = excesoAlmuerzo(row.Marcacion_2, row.Marcacion_3, 60);

        return {
          ...row,
          Tardanza_Entrada_min: tardanza,
          Dif_Marcacion_2_min: difM2 ?? 0,
          Dif_Marcacion_4_min: difM4 ?? 0,
          Dif_Entre_M2_y_M3_min: almuerzo,
        };
      });

      // ============================================================
      // DETALLE
      // ============================================================
      const detalle = asistencia.map((row) => ({
        ID: row.ID,
        Nombre: row.Nombre,
        Dia: row.Dia,
        Horario_Entrada: row.Horario_Entrada,
        Marcacion_1: row.Marcacion_1 || "",
        Marcacion_2: row.Marcacion_2 || "",
        Marcacion_3: row.Marcacion_3 || "",
        Marcacion_4: row.Marcacion_4 || "",
        Tardanza_Entrada_min: row.Tardanza_Entrada_min || 0,
        Dif_Marcacion_4_min: row.Dif_Marcacion_4_min ?? 0,
        Dif_Entre_M2_y_M3_min: row.Dif_Entre_M2_y_M3_min || 0,
      }));

      // ============================================================
      // RESUMEN EMPLEADO (CORREGIDO)
      // ============================================================
      const resumenMap = new Map();

      for (const row of asistencia) {
        const key = `${row.ID}__${row.Nombre}`;

        if (!resumenMap.has(key)) {
          resumenMap.set(key, {
            ID: row.ID,
            Nombre: row.Nombre,
            Total_Tardanza: 0,
            Total_Almuerzo: 0,
            Total_minutos: 0,
          });
        }

        const item = resumenMap.get(key);

        // tardanza entrada acumulada
        item.Total_Tardanza += row.Tardanza_Entrada_min || 0;

        // almuerzo acumulado correcto
        item.Total_Almuerzo += row.Dif_Entre_M2_y_M3_min || 0;
      }

      const resumen = Array.from(resumenMap.values()).map((r) => ({
        ...r,
        Total_minutos: (r.Total_Tardanza || 0) + (r.Total_Almuerzo || 0),
      }));

      resumen.sort((a, b) => b.Total_minutos - a.Total_minutos);

      addLog("📦 Generando archivo Excel...");
      const wbOut = XLSX.utils.book_new();

      const wsDetalle = XLSX.utils.json_to_sheet(detalle);
      const wsResumen = XLSX.utils.json_to_sheet(resumen);
      const wsBase = XLSX.utils.json_to_sheet(baseHorarios);

      darEstiloHoja(wsDetalle, detalle);
      darEstiloHoja(wsResumen, resumen);
      darEstiloHoja(wsBase, baseHorarios);

      XLSX.utils.book_append_sheet(wbOut, wsDetalle, "Detalle");
      XLSX.utils.book_append_sheet(wbOut, wsResumen, "Resumen_Empleado");
      XLSX.utils.book_append_sheet(wbOut, wsBase, "Base_Horarios");

      const excelBuffer = XLSX.write(wbOut, {
        bookType: "xlsx",
        type: "array",
        cellStyles: true,
      });

      const blob = new Blob([excelBuffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });

      saveAs(blob, "reporte_asistencia_procesado.xlsx");

      addLog("✅ PROCESAMIENTO COMPLETADO");
      addLog("💾 Archivo exportado: reporte_asistencia_procesado.xlsx");
      setStatus("Proceso completado correctamente.");
    } catch (error) {
      console.error(error);
      addLog(`❌ Error al procesar: ${error.message}`);
      setStatus("Ocurrió un error durante el procesamiento.");
    } finally {
      setIsProcessing(false);
    }
  };

  // ============================================================
  // UI
  // ============================================================
  return (
    <div className="app-shell">
      <div className="background-glow glow-1"></div>
      <div className="background-glow glow-2"></div>

      <main className="main-layout">
        {/* CABECERA */}
        <section className="hero-card">
          <div className="hero-left">
            <div className="hero-badge">Sistema Corporativo</div>
            <h1>Procesador de Asistencia BioTime</h1>
          
          </div>

          <div className="hero-right">
            <div className="hero-stat">
              <span className="hero-stat-label">Base Horarios</span>
              <span className="hero-stat-value">{baseHorarios.length}</span>
            </div>
          </div>
        </section>

        {/* PANEL PRINCIPAL */}
        <section className="workspace-card">
          <div className="steps-grid">
            {/* PASO 1 */}
            <div className="step-card">
              <div className="step-icon blue">
                <Upload size={20} />
              </div>
              <div className="step-number">1. Cargar archivo</div>
              <div className="step-text">
                Selecciona el archivo Excel exportado desde BioTime.
              </div>

              <label className="file-box">
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleFileChange}
                />
                <span>{fileName ? fileName : "Seleccionar archivo Excel"}</span>
              </label>
            </div>

            {/* PASO 2 */}
            <div className="step-card">
              <div className="step-icon amber">
                <Search size={20} />
              </div>
              <div className="step-number">2. Seleccionar hoja</div>
              <div className="step-text">
                Elige la hoja que contiene las marcaciones.
              </div>

              <select
                className="select-box"
                value={selectedSheet}
                onChange={(e) => setSelectedSheet(e.target.value)}
              >
                <option value="">Seleccionar hoja</option>
                {sheetNames.map((sheet) => (
                  <option key={sheet} value={sheet}>
                    {sheet}
                  </option>
                ))}
              </select>
            </div>

            {/* PASO 3 */}
            <div className="step-card">
              <div className="step-icon green">
                <Play size={20} />
              </div>
              <div className="step-number">3. Procesar y exportar</div>
              <div className="step-text">
                Genera automáticamente el Excel final profesional.
              </div>

              <button
                className="primary-btn"
                onClick={procesarArchivo}
                disabled={isProcessing}
              >
                {isProcessing ? (
                  <>
                    <Loader2 size={18} className="spin" />
                    Procesando...
                  </>
                ) : (
                  <>
                    <FileSpreadsheet size={18} />
                    Procesar y Exportar
                  </>
                )}
              </button>
            </div>
          </div>

         

          {/* CONSOLA */}
          <div className="console-card">
            <div className="console-header">
              <div className="console-title">
                <TerminalSquare size={18} />
                Consola operativa
              </div>

              <div className="console-lights">
                <span></span>
                <span></span>
                <span></span>
              </div>
            </div>

            <div className="console-body">
              {logs.length === 0 ? (
                <div className="console-empty">
                  Sistema listo. Esperando acciones del usuario...
                </div>
              ) : (
                logs.map((log, idx) => (
                  <div key={idx} className="console-line">
                    {log}
                  </div>
                ))
              )}
            </div>
          </div>
        </section>
      </main>
    </div>
  );
}