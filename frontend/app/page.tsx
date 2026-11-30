"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";
import JSZip from "jszip";
import * as XLSX from "xlsx";

type SlideTypeId =
  | "cw_risk_assessment"
  | "data_audit_export"
  | "hr_programs"
  | "org_changes"
  | "surveys"
  | "tools"
  | "t&c"
  | "trainings"
  | "wfr";

type SlideType = {
  id: SlideTypeId;
  label: string;
  description?: string;
  templateLabel?: string;
  excelLabel?: string;
};

const PPTX_EXCEL_DECK_TYPES = new Set<SlideTypeId>([
  "surveys",
  "hr_programs",
  "cw_risk_assessment",
  "org_changes",
  "tools",
  "t&c",
  "trainings",
  "wfr"
]);

type CellSpec =
  | { type: "cell"; ref: string }
  | { type: "cell"; value: string }
  | { type: "join"; refs: string[]; joinWith: string }
  | { type: "const"; value: string }
  | {
      type: "month_year";
      /** When true, uses the current local date; otherwise reads a date from ref */
      today?: boolean;
      ref?: string;
      format?: "Mon YYYY" | "MMMM YYYY" | "MM/YYYY";
    }
  | { type: "exceptions_summary" }
  | { type: "data_audit_summary" };

type SlideMapping = Record<number, Record<string, CellSpec>>;

/**
 * -----------------------------
 * MAPPINGS
 * -----------------------------
 */
const WFR_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", value: "N/A" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", value: "N/A" },
    "[3]": { type: "cell", ref: "G2" },
    "[4]": { type: "cell", ref: "H2" },
    "[5]": { type: "cell", ref: "J2" },
    "[6]": { type: "cell", ref: "DH2" },
  },
  5: {
    "[1]": { type: "cell", ref: "DI2" },
    "[2]": { type: "cell", ref: "DJ2" },
  },
  6: {
    "[1]": { type: "cell", ref: "DK2" },
    "[2]": { type: "cell", ref: "DL2" },
    "[3]": { type: "cell", ref: "DM2" },
  },
  7: {
    "[1]": { type: "cell", ref: "DN2" },
    "[2]": { type: "cell", ref: "DO2"},
    "[3]": { type: "cell", ref: "DP2"},
  },
  8: {
    "[1]": { type: "cell", ref: "DQ2" },
    "[2]": { type: "cell", ref: "DR2" },
  },
  9: {
    "[1]": { type: "cell", ref: "DS2" },
    "[2]": { type: "cell", ref: "DT2" },
    "[3]": { type: "cell", ref: "DU2" },
    "[4]": { type: "cell", ref: "DV2" },
  },
  10: {
    "[1]": { type: "cell", ref: "DW2" },
    "[2]": { type: "cell", ref: "DX2" },
    "[3]": { type: "cell", ref: "DY2" },
    "[4]": { type: "cell", ref: "DZ2" },
  },
  11: {
    "[1]": { type: "cell", ref: "EA2" },
    "[2]": { type: "cell", ref: "EB2" }, 
  },
  12: {
    "[1]": { type: "cell", ref: "EC2" },
  },
  13: {
    "[1]": { type: "cell", ref: "ED2" },
  },
  14: {
    "[1]": { type: "cell", ref: "EE2" },
    "[2]": { type: "cell", ref: "EF2" }, 
  },
  15: {
    "[1]": { type: "cell", ref: "EG2" },
    "[2]": { type: "cell", ref: "EH2" },
    "[3]": { type: "cell", ref: "EI2" },
  },
};

const TC_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "AM2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2" },
    "[4]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "AN2" },
    "[2]": { type: "cell", ref: "AP2" },
  },
  6: {
    "[1]": { type: "cell", ref: "AQ2" },
    "[2]": { type: "cell", ref: "AR2" },
    "[3]": { type: "cell", ref: "AS2" },
  },
  7: {
    "[1]": { type: "cell", ref: "AT2" },
    "[2]": { type: "join", refs: ["AU2", "AV2"], joinWith: " " },
    "[3]": { type: "cell", ref: "AX2"},
    "[4]": { type: "cell", ref: "AY2"},
  },
  8: {
    "[1]": { type: "cell", ref: "AL2" },
    "[2]": { type: "cell", ref: "BA2" },
    "[3]": { type: "join", refs: ["BC2", "BD2"], joinWith: " " },
  },
  9: {
    "[1]": { type: "cell", ref: "BB2" },
    "[2]": { type: "join", refs: ["BF2", "BG2"], joinWith: " " },
    "[3]": { type: "cell", value: "N/A" },
  },
  10: {
    "[1]": { type: "cell", ref: "EN2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " " },
  },
};

const TOOLS_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "BI2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2" },
    "[4]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "BJ2" },
    "[2]": { type: "cell", ref: "BL2" },
  },
  6: {
    "[1]": { type: "cell", value: "N/A" },
    "[2]": { type: "cell", value: "N/A" },
  },
  7: {
    "[1]": { type: "cell", ref: "BH2" },
    "[2]": { type: "cell", ref: "BN2"},
    "[3]": { type: "join", refs: ["BO2", "BP2"], joinWith: " " },
  },
  8: {
    "[1]": { type: "cell", value: "N/A" },
    "[2]": { type: "cell", value: "N/A" },
  },
  9: {
    "[1]": { type: "cell", ref: "BW2" },
    "[2]": { type: "cell", ref: "BZ2" },
    "[3]": { type: "join", refs: ["BR2", "BS2"], joinWith: " " },
  },
  10: {
    "[1]": { type: "cell", ref: "CS2" },
    "[2]": { type: "cell", ref: "CQ2" },
    "[3]": { type: "cell", ref: "CU2" },
  },
  11: {
    "[1]": { type: "cell", ref: "CT2" },
    "[2]": { type: "cell", ref: "CV2" },
    "[3]": { type: "cell", ref: "CW2" },
  },
  12: {
    "[1]": { type: "cell", ref: "CX2" },
    "[2]": { type: "cell", ref: "CZ2" },
    "[3]": { type: "cell", ref: "DA2" },
    "[4]": { type: "cell", ref: "CR2" },
  },
  13: {
    "[1]": { type: "cell", ref: "DB2" },
    "[2]": { type: "cell", ref: "DC2" },
    "[3]": { type: "cell", ref: "DD2" },
    "[4]": { type: "cell", ref: "DF2" },
  },
  14: {
    "[1]": { type: "cell", ref: "EN2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " " },
  },
};

const TRAININGS_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "CF2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2" },
    "[4]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "CG2" },
  },
  6: {
    "[1]": { type: "cell", value: "N/A" },
    "[2]": { type: "cell", value: "N/A" },
    "[3]": { type: "cell", value: "N/A" },
    "[4]": { type: "cell", value: "N/A" },
  },
  7: {
    "[1]": { type: "cell", ref: "CB2" },
    "[2]": { type: "join", refs: ["CJ2", "CK2"], joinWith: " " },
    "[3]": { type: "cell", ref: "CI"},
  },
  8: {
    "[1]": { type: "cell", ref: "CC2" },
    "[2]": { type: "cell", ref: "CD2" },
  },
  9: {
    "[1]": { type: "cell", value: "N/A" },
    "[2]": { type: "cell", ref: "CN2" },
    "[3]": { type: "cell", ref: "CO2" },
  },
  10: {
    "[1]": { type: "cell", ref: "CS2" },
  },
  11: {
    "[1]": { type: "cell", ref: "CQ2" },
    "[2]": { type: "cell", ref: "CU2" },
    "[3]": { type: "cell", ref: "CT2" },
  },
  12: {
    "[1]": { type: "cell", ref: "CV2" },
    "[2]": { type: "cell", ref: "CW2" },
    "[3]": { type: "cell", ref: "CX2" },
  },
  13: {
    "[1]": { type: "cell", ref: "CZ2" },
    "[2]": { type: "cell", ref: "DA2" },
    "[3]": { type: "cell", ref: "CR2" },
  },
  14: {
    "[1]": { type: "cell", ref: "DB2" },
    "[2]": { type: "cell", ref: "DC2" },
    "[3]": { type: "cell", ref: "DD2" },
    "[4]": { type: "cell", ref: "DF2" },
  },
  15: {
    "[1]": { type: "cell", ref: "EN2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " " },
  },
};

const ORG_CHANGES_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "M2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2" },
    "[4]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "N2" },
    "[2]": { type: "cell", ref: "P2" },
  },
  6: {
    "[1]": { type: "cell", ref: "Q2" },
    "[2]": { type: "cell", ref: "R2" },
    "[3]": { type: "cell", ref: "S2" },
  },
  7: {
    "[1]": { type: "cell", ref: "T2" },
    "[2]": { type: "join", refs: ["U2", "V2"], joinWith: " " },
    "[3]": { type: "cell", ref: "X2"},
    "[4]": { type: "cell", ref: "Y2"},
  },
  8: {
    "[1]": { type: "cell", ref: "L2" },
    "[2]": { type: "cell", ref: "AA2" },
    "[3]": { type: "join", refs: ["AC2", "AD2"], joinWith: " " },
  },
  9: {
    "[1]": { type: "cell", ref: "AB2"},
    "[2]": { type: "join", refs: ["AF2", "AG2"], joinWith: " " },
  },
  10: {
    "[1]": { type: "cell", ref: "AH2" },
    "[2]": { type: "cell", value: "N/A" },
    "[3]": { type: "cell", ref: "AI2" },
  },
  11: {
    "[1]": { type: "cell", ref: "EN2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " " },
  },
};

const SURVEYS_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "CF2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2" },
    "[4]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "CG2" },
  },
  6: {
    "[1]": { type: "cell", value: "N/A" },
    "[2]": { type: "cell", value: "N/A" },
    "[3]": { type: "cell", value: "N/A" },
  },
  7: {
    "[1]": { type: "cell", ref: "CA2" },
    "[2]": { type: "cell", ref: "CB2" },
    "[3]": { type: "cell", ref: "CI2" }, 
    "[4]": { type: "join", refs: ["CJ2", "CK2"], joinWith: " " },
  },
  8: {
    "[1]": { type: "cell", ref: "CC2" },
    "[2]": { type: "cell", ref: "CD2" },
    "[3]": { type: "cell", value: "N/A" },
  },
  9: {
    "[1]": { type: "cell", ref: "CR2" },
    "[2]": { type: "cell", ref: "CN2" },
    "[3]": { type: "cell", ref: "CO2" },
    "[4]": { type: "cell", ref: "CS2" }, 
  },
  10: {
    "[1]": { type: "cell", ref: "CQ2" },
    "[2]": { type: "cell", ref: "CU2" },
    "[3]": { type: "cell", ref: "CT2" },
  },
  11: {
    "[1]": { type: "cell", ref: "CV2" },
    "[2]": { type: "cell", ref: "CW2" },
    "[3]": { type: "cell", ref: "CX2" },
  },
  12: {
    "[1]": { type: "cell", ref: "CZ2" },
    "[2]": { type: "cell", ref: "DA2" },
  },
  13:{
    "[1]": { type: "cell", ref: "DB2" },
    "[2]": { type: "cell", ref: "DC2" },
    "[3]": { type: "cell", ref: "DF2" },
    "[4]": { type: "cell", ref: "DD2" },
  },
  14: {
    "[1]": { type: "cell", ref: "EN2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " " }, 
  },
};

const NEW_TOOLS_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
    "TYPE OF PROJECT": { type: "cell", ref: "K2" },
  },
  3: {
    "[1]": { type: "cell", ref: "BZ2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "const", value: "N/A" },
    "[3]": { type: "cell", ref: "G2" },
    "[4]": { type: "cell", ref: "H2" },
    "[5]": { type: "cell", ref: "J2" },
  },
  5: {
    "[1]": { type: "cell", ref: "CA2" },
    "[2]": { type: "const", value: "N/A" },
  },
  6: {
    "[1]": { type: "const", value: "N/A" },
    "[2]": { type: "const", value: "N/A" },
    "[3]": { type: "const", value: "N/A" },
    "[4]": { type: "const", value: "N/A" },
  },
  7: {
    "[1]": { type: "const", value: "N/A" },
  },
  8: {
    "[1]": { type: "cell", ref: "BW2" },
    "[2]": { type: "join", refs: ["CD2", "CE2"], joinWith: " " },
    "[3]": { type: "cell", ref: "CC2" },
  },
  9: {
    "[1]": { type: "cell", ref: "BX2" },
    "[2]": { type: "cell", ref: "CH2" },
    "[3]": { type: "cell", ref: "CI2" },
    "[4]": { type: "cell", ref: "BN2" },
  },
  10: {
    "[1]": { type: "cell", ref: "CJ2" },
    "[2]": { type: "cell", ref: "CK2" },
    "[3]": { type: "cell", ref: "CL2" },
    "[4]": { type: "cell", ref: "CM2" },
    "[5]": { type: "cell", ref: "CN2" },
    "[6]": { type: "cell", ref: "CO2" },
    "[7]": { type: "cell", ref: "CP2" },
  },
  11: {
    "[1]": { type: "cell", ref: "CQ2" },
    "[2]": { type: "cell", ref: "CR2" },
    "[3]": { type: "cell", ref: "CS2" },
    "[4]": { type: "cell", ref: "CT2" },
    "[5]": { type: "cell", ref: "CU2" },
    "[6]": { type: "cell", ref: "CV2" },
    "[7]": { type: "cell", ref: "CX2" },
  },
  12: {
    "[1]": { type: "cell", ref: "CY2" },
    "[2]": { type: "cell", ref: "CZ2" },
    "[3]": { type: "cell", ref: "DB2" },
    "[4]": { type: "cell", ref: "DC2" },
  },
  13: {
    "[1]": { type: "cell", ref: "DG2" },
    "[2]": { type: "cell", ref: "DI2" },
  },
};

const CW_RISK_ASSESSMENT_MAPPING: SlideMapping = {
  1: {
    "[1]": { type: "cell", ref: "J2" },
    "[2]": { type: "month_year", today: true, format: "Mon YYYY" },
  },
  3: {
    "[1]": { type: "cell", ref: "K2" },
    "[2]": { type: "cell", ref: "K3" },
    "[3]": { type: "cell", ref: "K4" },
    "[4]": { type: "cell", ref: "K5" },
  },
  4: {
    "[1]": { type: "exceptions_summary" },
    "[2]": { type: "data_audit_summary" },
  },
  5: {
    "[A1]": { type: "cell", ref: "K2" },
    "[A2]": { type: "cell", ref: "L2" },
    "[A3]": { type: "cell", ref: "M2" },
    "[A4]": { type: "cell", ref: "N2" },

    "[B1]": { type: "cell", ref: "K3" },
    "[B2]": { type: "cell", ref: "L3" },
    "[B3]": { type: "cell", ref: "M3" },
    "[B4]": { type: "cell", ref: "N3" },

    "[C1]": { type: "cell", ref: "K4" },
    "[C2]": { type: "cell", ref: "L4" },
    "[C3]": { type: "cell", ref: "M4" },
    "[C4]": { type: "cell", ref: "N4" },

    "[D1]": { type: "cell", ref: "K5" },
    "[D2]": { type: "cell", ref: "L5" },
    "[D3]": { type: "cell", ref: "M5" },
    "[D4]": { type: "cell", ref: "N5" },

    "[E1]": { type: "cell", ref: "K6" },
    "[E2]": { type: "cell", ref: "L6" },
    "[E3]": { type: "cell", ref: "M6" },
    "[E4]": { type: "cell", ref: "N6" },

    "[F1]": { type: "cell", ref: "K7" },
    "[F2]": { type: "cell", ref: "L7" },
    "[F3]": { type: "cell", ref: "M7" },
    "[F4]": { type: "cell", ref: "N7" },
  },
  6: {
    "[A1]": { type: "cell", ref: "O2" },
    "[A2]": { type: "cell", ref: "P2" },
    "[A3]": { type: "cell", ref: "Q2" },
    "[A4]": { type: "cell", ref: "R2" },
    "[A5]": { type: "cell", ref: "S2" },
    "[A6]": { type: "cell", ref: "T2" },

    "[B1]": { type: "cell", ref: "O3" },
    "[B2]": { type: "cell", ref: "P3" },
    "[B3]": { type: "cell", ref: "Q3" },
    "[B4]": { type: "cell", ref: "R3" },
    "[B5]": { type: "cell", ref: "S3" },
    "[B6]": { type: "cell", ref: "T3" },

    "[C1]": { type: "cell", ref: "O4" },
    "[C2]": { type: "cell", ref: "P4" },
    "[C3]": { type: "cell", ref: "Q4" },
    "[C4]": { type: "cell", ref: "R4" },
    "[C5]": { type: "cell", ref: "S4" },
    "[C6]": { type: "cell", ref: "T4" },

    "[D1]": { type: "cell", ref: "O5" },
    "[D2]": { type: "cell", ref: "P5" },
    "[D3]": { type: "cell", ref: "Q5" },
    "[D4]": { type: "cell", ref: "R5" },
    "[D5]": { type: "cell", ref: "S5" },
    "[D6]": { type: "cell", ref: "T5" },

    "[E1]": { type: "cell", ref: "O6" },
    "[E2]": { type: "cell", ref: "P6" },
    "[E3]": { type: "cell", ref: "Q6" },
    "[E4]": { type: "cell", ref: "R6" },
    "[E5]": { type: "cell", ref: "S6" },
    "[E6]": { type: "cell", ref: "T6" },

    "[F1]": { type: "cell", ref: "O7" },
    "[F2]": { type: "cell", ref: "P7" },
    "[F3]": { type: "cell", ref: "Q7" },
    "[F4]": { type: "cell", ref: "R7" },
    "[F5]": { type: "cell", ref: "S7" },
    "[F6]": { type: "cell", ref: "T7" },
  },
};

const HR_PROGRAMS_MAPPING: SlideMapping = {
  1: {
    "NAME OF PROJECT": { type: "cell", ref: "F2" },
  },
  3: {
    "[1]": { type: "cell", ref: "AM2" },
  },
  4: {
    "[1]": { type: "cell", ref: "I2" },
    "[2]": { type: "cell", ref: "G2" },
    "[3]": { type: "cell", ref: "H2"},
    "[4]": { type: "cell", ref: "J2"},
  },
  5: {
    "[1]": { type: "cell", ref: "AN2" },
    "[2]": { type: "cell", ref: "AP2" },
  },
  6: {
     "[1]": { type: "cell", ref: "AQ2" },
     "[2]": { type: "cell", ref: "AR2" },
     "[3]": { type: "cell", ref: "AS2"},
  },
  7: {
    "[1]": { type: "cell", ref: "AT2" },
    "[2]": { type: "join", refs: ["AU2", "AV2"], joinWith: " "},
    "[3]": { type: "cell", ref: "AX2"},
    "[4]": { type: "cell", ref: "AY2"},
  },
  8: {
    "[1]": { type: "cell", ref: "AL2" },
    "[2]": { type: "cell", ref: "BA2" },
    "[3]": { type: "join", refs: ["BC2", "BD2"], joinWith: " "},
  },
  9: {
    "[1]": { type: "join", refs: ["BF2", "BG2"], joinWith: " " },
    "[2]": { type: "const", value: "N/A" },
  },
 10: {
    "[1]": { type: "cell", ref: "EW2" },
    "[2]": { type: "join", refs: ["EL2", "EM2"], joinWith: " "},
  },
};


const SLIDE_DEFS: Array<SlideType & { mapping: SlideMapping }> = [
  {
    id: "cw_risk_assessment",
    label: "CW Risk Assessment",
    description:
      "Upload the CW Risk Assessment template, Forms Responses (.xlsx), Dashboard Data (.xlsx), and the other CW inputs to generate the filled deck.",
    mapping: CW_RISK_ASSESSMENT_MAPPING,
  },
  {
    id: "data_audit_export",
    label: "Data Audit Export",
    description:
      "Upload a Data Audit workbook and download the flagged records as an .xlsx file.",
    mapping: {},
  },
  {
    id: "hr_programs",
    label: "HR Programs",
    description:
      "Upload the HR Programs PPTX template + Excel file to generate the filled deck.",
    templateLabel: "HR Programs Template (.pptx)",
    excelLabel: "Forms Responses (.xlsx)",
    mapping: HR_PROGRAMS_MAPPING,
  },
  {
    id: "org_changes",
    label: "Organization Changes",
    description:
        "Upload the Org Changes PPTX template + Excel file to generate the filled deck.",
    mapping: ORG_CHANGES_MAPPING,
  },
  {
    id: "surveys",
    label: "Surveys",
    description:
      "Upload the survey PPTX template + Excel file to generate the filled deck.",
    mapping: SURVEYS_MAPPING,
  },
  {
    id: "tools",
    label: "Tools & Process Introduction/Optimization",
    description:
      "Upload the tools PPTX template + Excel file to generate the filled deck.",
    mapping: TOOLS_MAPPING,
  },
  {
    id: "t&c",
    label: "T&C",
    description:
      "Upload the T&C PPTX template + Excel file to generate the filled deck.",
    mapping: TC_MAPPING,
  },
  {
    id: "trainings",
    label: "Trainings",
    description:
      "Upload the training PPTX template + Excel file to generate the filled deck.",
    mapping: TRAININGS_MAPPING,
  },
  {
    id: "wfr",
    label: "WFR",
    description:
      "Upload the WFR PPTX template + Excel file to generate the filled deck.",
    mapping: WFR_MAPPING,
  },
];

type CwDashboard = {
  table1: string[][];
  table2: string[][];
  pieLabels: string[];
  pieValues: number[];
  pieTitle: string;
};

type RawRow = {
  count: number;
  employeeType: string;
  groupF: string;
  groupJ: string;
  workLocationCountryDesc: string;
};

type AuditSeverity = "" | "MANUAL_REVIEW" | "ERROR";

type AuditWorkingRow = Record<string, any> & {
  _country: string;
  _supplier_ac: string;
  _supplier_ad: string;
  _jobtitle: string;
  _cw_type: string;
  _begin: Date | null;
  _end: Date | null;
  _duration_days: number | null;
  _duration_months: number | null;
  _age: number | null;
  _loa_replacement: boolean;
  _reasons: string[];
  _severity: AuditSeverity;
};

type AuditRunResult = {
  flaggedRows: AuditWorkingRow[];
  exportRows: Record<string, any>[];
  summary: string;
};

/**
 * -----------------------------
 * PAGE
 * -----------------------------
 */

export default function Page() {
  const [slideType, setSlideType] = useState<SlideTypeId>(SLIDE_DEFS[0]!.id);
  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [excelFile, setExcelFile] = useState<File | null>(null);

  const [rawDataFile, setRawDataFile] = useState<File | null>(null);
  const [dataAuditFile, setDataAuditFile] = useState<File | null>(null);

  const [cwDash, setCwDash] = useState<CwDashboard | null>(null);
  const [cwCountry, setCwCountry] = useState<string>("");

  const [exceptionsFile, setExceptionsFile] = useState<File | null>(null);
  const [exceptionsQuarter, setExceptionsQuarter] = useState<string>("");
  const [exceptionsCountry, setExceptionsCountry] = useState<string>("");

  const [isSubmitting, setIsSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);

  const [resetKey, setResetKey] = useState(0);

  const templateInputRef = useRef<HTMLInputElement | null>(null);
  const excelInputRef = useRef<HTMLInputElement | null>(null);
  const rawInputRef = useRef<HTMLInputElement | null>(null);
  const dataAuditInputRef = useRef<HTMLInputElement | null>(null);
  const exceptionsInputRef = useRef<HTMLInputElement | null>(null);
  const dataAuditOnlyInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    setError(null);
    setSuccessMsg(null);

    if (slideType === "data_audit_export") {
      setTemplateFile(null);
      setExcelFile(null);
      setRawDataFile(null);
      setExceptionsFile(null);
      setExceptionsQuarter("");
      setExceptionsCountry("");
      setCwCountry("");
      setCwDash(null);
      if (templateInputRef.current) templateInputRef.current.value = "";
      if (excelInputRef.current) excelInputRef.current.value = "";
      if (rawInputRef.current) rawInputRef.current.value = "";
      if (exceptionsInputRef.current) exceptionsInputRef.current.value = "";
    } else if (slideType !== "cw_risk_assessment") {
      setRawDataFile(null);
      setDataAuditFile(null);
      setExceptionsFile(null);
      setExceptionsQuarter("");
      setExceptionsCountry("");
      setCwCountry("");
      setCwDash(null);
      if (rawInputRef.current) rawInputRef.current.value = "";
      if (dataAuditInputRef.current) dataAuditInputRef.current.value = "";
      if (dataAuditOnlyInputRef.current) dataAuditOnlyInputRef.current.value = "";
      if (exceptionsInputRef.current) exceptionsInputRef.current.value = "";
    }
  }, [slideType]);

  const selectedSlideDef = useMemo(
    () => SLIDE_DEFS.find((s) => s.id === slideType),
    [slideType]
  );

  const canSubmit = useMemo(() => {
    if (isSubmitting) return false;

    if (slideType === "data_audit_export") {
      return Boolean(dataAuditFile);
    }

    if (!PPTX_EXCEL_DECK_TYPES.has(slideType)) return false;
    if (!(templateFile && excelFile)) return false;

    if (slideType === "cw_risk_assessment") {
      return Boolean(
        rawDataFile &&
          dataAuditFile &&
          exceptionsFile &&
          exceptionsQuarter.trim() &&
          exceptionsCountry.trim() &&
          cwCountry.trim()
      );
    }

    return true;
  }, [
    slideType,
    templateFile,
    excelFile,
    rawDataFile,
    dataAuditFile,
    exceptionsFile,
    exceptionsQuarter,
    exceptionsCountry,
    cwCountry,
    isSubmitting,
  ]);

  function handleReset() {
    setError(null);
    setSuccessMsg(null);
    setCwDash(null);
    setSlideType(SLIDE_DEFS[0]!.id);
    setTemplateFile(null);
    setExcelFile(null);
    setRawDataFile(null);
    setDataAuditFile(null);
    setCwCountry("");
    setExceptionsFile(null);
    setExceptionsQuarter("");
    setExceptionsCountry("");
    setIsSubmitting(false);
    setResetKey((k) => k + 1);
  }

  async function handleGenerate() {
    setError(null);
    setSuccessMsg(null);
    setCwDash(null);

    if (slideType === "data_audit_export") {
      if (!dataAuditFile) {
        setError("For Data Audit Export, upload the Data Audit (.xlsx) file.");
        return;
      }

      const auditLower = dataAuditFile.name.toLowerCase();
      if (
        !(
          auditLower.endsWith(".xlsx") ||
          auditLower.endsWith(".xls") ||
          auditLower.endsWith(".xlsm")
        )
      ) {
        setError("Data Audit must be a .xlsx, .xlsm, or .xls file.");
        return;
      }
    } else if (!PPTX_EXCEL_DECK_TYPES.has(slideType)) {
      setError("Unsupported slide type.");
      return;
    } else if (!templateFile || !excelFile) {
      const deckLabel = selectedSlideDef?.label ?? "this template";
      setError(`For ${deckLabel}, upload both a PPTX template and an Excel file.`);
      return;
    }

    if (slideType === "cw_risk_assessment") {
      if (!rawDataFile) {
        setError("For CW Risk Assessment, upload the Dashboard Data (.xlsx) file too.");
        return;
      }
      if (!dataAuditFile) {
        setError("For CW Risk Assessment, upload the Data Audit (.xlsx) file too.");
        return;
      }
      if (!exceptionsFile) {
        setError("For CW Risk Assessment, upload the Exceptions (.csv) file too.");
        return;
      }

      const c = cwCountry.trim();
      if (!c) {
        setError(
          'For CW Risk Assessment, enter a country to filter Dashboard Data by (Column I: "Work Location Country Desc").'
        );
        return;
      }

      const qRaw = exceptionsQuarter.trim();
      if (!qRaw) {
        setError(
          "For CW Risk Assessment, enter at least one quarter for Exceptions (matches Column D)."
        );
        return;
      }
      const parsedQuarters = qRaw
        .split(",")
        .map((x) => x.trim())
        .filter(Boolean);
      if (parsedQuarters.length > 4) {
        setError("For CW Risk Assessment, enter up to 4 quarters for Exceptions.");
        return;
      }
      if (parsedQuarters.length === 0) {
        setError(
          "For CW Risk Assessment, enter at least one valid quarter for Exceptions (matches Column D)."
        );
        return;
      }

      const ec = exceptionsCountry.trim();
      if (!ec) {
        setError("For CW Risk Assessment, enter a country for Exceptions (matches Column F).");
        return;
      }
    }

    if (PPTX_EXCEL_DECK_TYPES.has(slideType)) {
      if (!templateFile || !excelFile) {
        setError("Upload both a PPTX template and an Excel file.");
        return;
      }

      if (!templateFile.name.toLowerCase().endsWith(".pptx")) {
        setError("Template must be a .pptx file.");
        return;
      }

      const excelLower = excelFile.name.toLowerCase();
      if (
        !(
          excelLower.endsWith(".xlsx") ||
          excelLower.endsWith(".xls") ||
          excelLower.endsWith(".xlsm")
        )
      ) {
        setError("Excel must be a .xlsx, .xlsm, or .xls file.");
        return;
      }
    }

    if (slideType === "cw_risk_assessment") {
      const rawLower = rawDataFile!.name.toLowerCase();
      if (
        !(
          rawLower.endsWith(".xlsx") ||
          rawLower.endsWith(".xls") ||
          rawLower.endsWith(".xlsm")
        )
      ) {
        setError("Dashboard Data must be a .xlsx, .xlsm, or .xls file.");
        return;
      }

      const auditLower = dataAuditFile!.name.toLowerCase();
      if (
        !(
          auditLower.endsWith(".xlsx") ||
          auditLower.endsWith(".xls") ||
          auditLower.endsWith(".xlsm")
        )
      ) {
        setError("Data Audit must be a .xlsx, .xlsm, or .xls file.");
        return;
      }

      const exLower = exceptionsFile!.name.toLowerCase();
      if (!exLower.endsWith(".csv")) {
        setError("Exceptions must be a .csv file.");
        return;
      }
    }

    const mapping = selectedSlideDef?.mapping;

    if (PPTX_EXCEL_DECK_TYPES.has(slideType)) {
      if (!mapping) {
        setError("No mapping found for this slide type.");
        return;
      }

      const slideLabel = selectedSlideDef?.label ?? "selected";
      if (Object.keys(mapping).length === 0) {
        setError(`The "${slideLabel}" slide type mapping is empty.`);
        return;
      }
    }

    setIsSubmitting(true);

    try {
      if (slideType === "data_audit_export") {
        const auditBuf = await dataAuditFile!.arrayBuffer();
        const auditWb = XLSX.read(auditBuf, { type: "array", cellDates: true });

        const auditSheetName = auditWb.SheetNames[0];
        if (!auditSheetName) {
          throw new Error("No worksheet found in Data Audit file.");
        }

        const auditSheet = auditWb.Sheets[auditSheetName];
        if (!auditSheet) {
          throw new Error(`Worksheet "${auditSheetName}" could not be read.`);
        }

        const auditInputRows = XLSX.utils.sheet_to_json<Record<string, any>>(
          auditSheet,
          { defval: "" }
        );

        const auditRun = runDataAudit(auditInputRows, "");

        const flaggedWs = XLSX.utils.json_to_sheet(auditRun.exportRows);
        const flaggedWb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(flaggedWb, flaggedWs, "Flagged Records");

        XLSX.writeFile(flaggedWb, "cw_data_audit_flagged.xlsx");

        setSuccessMsg(
          "Generated! Your flagged Data Audit workbook should download automatically."
        );
        return;
      }

      // ---- Read Excel (Risk Assessment) in-browser ----
      if (!excelFile) {
        throw new Error("Excel file is missing.");
      }
      const excelArrayBuf = await excelFile.arrayBuffer();
      const workbook = XLSX.read(excelArrayBuf, {
        type: "array",
        cellDates: true,
      });

      const sheetName = workbook.SheetNames[0];
      if (!sheetName) throw new Error("No worksheet found in Excel file.");

      const sheet = workbook.Sheets[sheetName];
      if (!sheet) throw new Error(`Worksheet "${sheetName}" could not be read.`);

      const getCellObj = (ref: string) => {
        const cell = (sheet as Record<string, any>)?.[ref];
        return cell ?? null;
      };

      const getCell = (ref: string): string => {
        const cell = getCellObj(ref);
        if (!cell || cell.v == null) return "N/A";
        const v = String(cell.w ?? cell.v).trim();
        return v === "" ? "N/A" : v;
      };

      const formatMonthYearValues = (
        month: number,
        year: number,
        format: "Mon YYYY" | "MMMM YYYY" | "MM/YYYY" = "Mon YYYY"
      ): string => {
        if (!month || !year) return "N/A";

        const monShort = [
          "Jan",
          "Feb",
          "Mar",
          "Apr",
          "May",
          "Jun",
          "Jul",
          "Aug",
          "Sep",
          "Oct",
          "Nov",
          "Dec",
        ];
        const monLong = [
          "January",
          "February",
          "March",
          "April",
          "May",
          "June",
          "July",
          "August",
          "September",
          "October",
          "November",
          "December",
        ];

        if (format === "MM/YYYY") {
          const mm = String(month).padStart(2, "0");
          return `${mm}/${year}`;
        }

        if (format === "MMMM YYYY") {
          const longName = monLong[month - 1];
          if (!longName) return "N/A";
          return `${longName} ${year}`;
        }

        const shortName = monShort[month - 1];
        if (!shortName) return "N/A";
        return `${shortName} ${year}`;
      };

      const formatMonthYearFromCell = (
        ref: string,
        format: "Mon YYYY" | "MMMM YYYY" | "MM/YYYY" = "Mon YYYY"
      ): string => {
        const cell = getCellObj(ref);
        if (!cell || cell.v == null) return "N/A";

        let month: number | null = null;
        let year: number | null = null;

        if (cell.v instanceof Date && !isNaN(cell.v.getTime())) {
          month = cell.v.getMonth() + 1;
          year = cell.v.getFullYear();
        }

        if ((month == null || year == null) && typeof cell.v === "number") {
          const parsed = XLSX.SSF.parse_date_code(cell.v);
          if (parsed && parsed.m && parsed.y) {
            month = parsed.m;
            year = parsed.y;
          }
        }

        if (month == null || year == null) {
          const s = String(cell.w ?? cell.v).trim();
          const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
          if (m) {
            month = Number(m[1]);
            const yRaw = m[3];
            year = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
          }
        }

        if (!month || !year) return "N/A";
        return formatMonthYearValues(month, year, format);
      };

      // ---- Exceptions summary ----
      let exceptionsSummary = "N/A";

      if (slideType === "cw_risk_assessment" && exceptionsFile) {
        const exText = await exceptionsFile.text();
        const rows = parseCsvToRows(exText);

        const dataRows = rows.filter((r) =>
          r.some((x) => String(x ?? "").trim() !== "")
        );
        const hasHeader = dataRows.length > 0;

        const quarterValues = exceptionsQuarter
          .split(",")
          .map((x) => x.trim().toLowerCase())
          .filter(Boolean);
        const quarterNeedles = new Set(quarterValues);
        const cNeedle = exceptionsCountry.trim().toLowerCase();

        const matches = (hasHeader ? dataRows.slice(1) : dataRows).filter((r) => {
          const q = String(r?.[3] ?? "").trim().toLowerCase();
          const c = String(r?.[5] ?? "").trim().toLowerCase();
          return quarterNeedles.has(q) && c === cNeedle;
        });

        const num = matches.length;

        const typeSet = new Set<string>();
        for (const r of matches) {
          const t = String(r?.[8] ?? "").trim();
          if (t) typeSet.add(t);
        }

        const types = Array.from(typeSet).sort((a, b) => a.localeCompare(b));
        const typeList = types.length ? types.join(", ") : "None";
        exceptionsSummary = `${num} exception requests: ${typeList}`;
      }

      // ---- Data Audit summary + export ----
      let dataAuditSummary = "N/A";

      if (slideType === "cw_risk_assessment" && dataAuditFile) {
        const auditBuf = await dataAuditFile.arrayBuffer();
        const auditWb = XLSX.read(auditBuf, { type: "array", cellDates: true });

        const auditSheetName = auditWb.SheetNames[0];
        if (!auditSheetName) throw new Error("No worksheet found in Data Audit file.");

        const auditSheet = auditWb.Sheets[auditSheetName];
        if (!auditSheet) {
          throw new Error(`Worksheet "${auditSheetName}" could not be read.`);
        }

        const auditInputRows = XLSX.utils.sheet_to_json<Record<string, any>>(
          auditSheet,
          { defval: "" }
        );

        const auditRun = runDataAudit(auditInputRows, cwCountry.trim());
        dataAuditSummary = auditRun.summary;

        const flaggedWs = XLSX.utils.json_to_sheet(auditRun.exportRows);
        const flaggedWb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(flaggedWb, flaggedWs, "Flagged Records");
        XLSX.writeFile(
          flaggedWb,
          `cw_data_audit_flagged_${sanitizeFilename(cwCountry.trim() || "all")}.xlsx`
        );
      }

      const resolveSpec = (spec: CellSpec): string => {
  if (spec.type === "cell") {
    return "ref" in spec ? getCell(spec.ref) : spec.value;
  }

  if (spec.type === "const") return spec.value;

  if (spec.type === "month_year") {
    const fmt = spec.format ?? "Mon YYYY";
    if (spec.today) {
      const d = new Date();
      return formatMonthYearValues(d.getMonth() + 1, d.getFullYear(), fmt);
    }
    if (!spec.ref) return "N/A";
    return formatMonthYearFromCell(spec.ref, fmt);
  }

  if (spec.type === "exceptions_summary") {
    return exceptionsSummary || "N/A";
  }

  if (spec.type === "data_audit_summary") {
    return dataAuditSummary || "N/A";
  }

  const parts = spec.refs
    .map(getCell)
    .map((v) => String(v ?? "").trim())
    .filter((v) => v.length > 0 && v !== "N/A");

  return parts.length ? parts.join(spec.joinWith) : "N/A";
};

      // ---- If CW: compute dashboard outputs for the page ----
      if (slideType === "cw_risk_assessment" && rawDataFile) {
        const rawBuf = await rawDataFile.arrayBuffer();
        const rawWb = XLSX.read(rawBuf, { type: "array", cellDates: true });

        const rawSheetName = rawWb.SheetNames[0];
        if (!rawSheetName) throw new Error("No worksheet found in Dashboard Data file.");

        const rawSheet = rawWb.Sheets[rawSheetName];
        if (!rawSheet) throw new Error(`Worksheet "${rawSheetName}" could not be read.`);

        const rowsAll = sheetToRawRows(rawSheet);

        const targetCountry = cwCountry.trim().toLowerCase();
        const rows = rowsAll.filter(
          (r) =>
            String(r.workLocationCountryDesc ?? "").trim().toLowerCase() ===
            targetCountry
        );

        if (rows.length === 0) {
          setError(
            `No Dashboard Data rows matched country "${cwCountry.trim()}" in Column I (Work Location Country Desc).`
          );
          setIsSubmitting(false);
          return;
        }

        const byEmp = groupSum(rows, "employeeType").sort(
          (a, b) => b.value - a.value
        );
        const total = byEmp.reduce((s, x) => s + x.value, 0) || 1;

        const table1: string[][] = [
          ["Employee Type", "Total #", "% of Total"],
          ...byEmp.map((x) => [
            x.key,
            String(Math.round(x.value)),
            `${((x.value / total) * 100).toFixed(1)}%`,
          ]),
        ];

        const pv = pivot(rows);
        const table2: string[][] = [
          ["Employee Type", ...pv.colKeys],
          ...pv.rowKeys.map((rk) => {
            const rowMap = pv.data.get(rk);
            return [
              rk,
              ...pv.colKeys.map((ck) => String(Math.round(rowMap?.get(ck) ?? 0))),
            ];
          }),
        ];

        // Pie categories: Regular, Temporary, OSC, AC (in that order)
const pieOrder = ["Regular", "Temporary", "OSC", "AC"];
const pieTotals = new Map<string, number>(pieOrder.map((k) => [k, 0]));

for (const r of rows) {
  let cat: string | null = null;
  const regTemp = norm(r.employeeType); // Worker Reg / Temp Desc
  const perType = norm(r.groupF);       // Per Type Desc

  if (regTemp === "regular") cat = "Regular";
  else if (regTemp === "temporary") cat = "Temporary";
  else if (perType === "outsourced service contractor") cat = "OSC";
  else if (perType === "agency contractor") cat = "AC";

  if (cat) pieTotals.set(cat, (pieTotals.get(cat) ?? 0) + r.count);
}

const byF = pieOrder
  .map((k) => ({ key: k, value: pieTotals.get(k) ?? 0 }))
  .filter((x) => x.value > 0);

        setCwDash({
          table1,
          table2,
          pieTitle: "Workforce Distribution",
          pieLabels: byF.map((x) => x.key),
          pieValues: byF.map((x) => x.value),
        });
      }

      // ---- Read PPTX (zip) in-browser ----
      if (!templateFile) {
        throw new Error("Template file is missing.");
      }
      const pptxArrayBuf = await templateFile.arrayBuffer();
      const zip = await JSZip.loadAsync(pptxArrayBuf);

      const resolvedMapping: SlideMapping = mapping ?? {};
      const slidePathsByDeckOrder = await resolvePresentationSlidePaths(zip);

      const missingPlaceholders: string[] = [];

      for (const [slideNumStr, placeholders] of Object.entries(resolvedMapping)) {
        const slideNum = Number(slideNumStr);
        const slidePath =
          slidePathsByDeckOrder.length > 0
            ? slidePathsByDeckOrder[slideNum - 1]
            : `ppt/slides/slide${slideNum}.xml`;
        if (!slidePath) continue;

        const file = zip.file(slidePath);
        if (!file) continue;

        let xml = await file.async("string");

        for (const [needle, spec] of Object.entries(placeholders)) {
          const value = escapeXml(resolveSpec(spec));
          if (!xml.includes(needle)) {
            missingPlaceholders.push(`slide ${slideNum}: ${needle}`);
            continue;
          }
          xml = xml.split(needle).join(value);
        }

        zip.file(slidePath, xml);
      }

      if (missingPlaceholders.length > 0) {
        throw new Error(
          `Template placeholders were not found for ${missingPlaceholders
            .slice(0, 12)
            .join(", ")}${missingPlaceholders.length > 12 ? ", ..." : ""}. ` +
            "Use a clean template with placeholder tokens (not a previously generated deck)."
        );
      }

      const outArrayBuffer = await zip.generateAsync({ type: "arraybuffer" });
      const outBlob = new Blob([outArrayBuffer], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      });

      downloadBlob(outBlob, `generated_${slideType}.pptx`);
      setSuccessMsg(getGenerateSuccessMessage(slideType));
    } catch (e: unknown) {
      const message =
        e instanceof Error
          ? e.message
          : "Something went wrong generating the slides.";
      setError(message);
    } finally {
      setIsSubmitting(false);
    }
  }

  return (
    <main style={styles.page}>
      <div style={styles.card}>
        <h1 style={styles.h1}>HR Compliance</h1>
        <p style={styles.sub}>
          Select a slide type, upload a PPTX template + Excel data, and generate
          a filled deck.
        </p>

        <div style={styles.section}>
          <label style={styles.label}>Slide type</label>
          <select
            value={slideType}
            onChange={(e) => setSlideType(e.target.value as SlideTypeId)}
            style={styles.select}
            disabled={isSubmitting}
          >
            {SLIDE_DEFS.map((t) => (
              <option key={t.id} value={t.id}>
                {t.label}
              </option>
            ))}
          </select>

          {selectedSlideDef?.description && (
            <div style={styles.helperText}>{selectedSlideDef.description}</div>
          )}
        </div>

        {PPTX_EXCEL_DECK_TYPES.has(slideType) && (
          <div key={resetKey}>
            <div style={styles.section}>
            <label style={styles.label}>
              {selectedSlideDef?.templateLabel ?? "Template (.pptx)"}
            </label>
            <input
              ref={templateInputRef}
              type="file"
              accept=".pptx"
              onChange={(e) => setTemplateFile(e.target.files?.[0] ?? null)}
              disabled={isSubmitting}
              style={styles.visuallyHiddenFile}
              tabIndex={-1}
              aria-hidden={true}
            />
            <button
              type="button"
              onClick={() => templateInputRef.current?.click()}
              disabled={isSubmitting}
              style={{
                ...styles.fileButton,
                background: templateFile
                  ? "rgba(34,197,94,0.12)"
                  : "rgba(96,125,255,0.12)",
                border: templateFile
                  ? "2px solid rgba(34,197,94,0.5)"
                  : "2px dashed rgba(96,125,255,0.5)",
              }}
            >
              <span style={{ fontSize: 20, marginRight: 8 }}>
                {templateFile ? "✓" : "📎"}
              </span>
              {templateFile
                ? templateFile.name
                : `Choose ${selectedSlideDef?.templateLabel ?? "Template (.pptx)"}`}
            </button>
          </div>

          <div style={styles.section}>
            <label style={styles.label}>
              {selectedSlideDef?.excelLabel ?? "Forms Responses (.xlsx)"}
            </label>
            <input
              ref={excelInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm"
              onChange={(e) => setExcelFile(e.target.files?.[0] ?? null)}
              disabled={isSubmitting}
              style={styles.visuallyHiddenFile}
              tabIndex={-1}
              aria-hidden={true}
            />
            <button
              type="button"
              onClick={() => excelInputRef.current?.click()}
              disabled={isSubmitting}
              style={{
                ...styles.fileButton,
                background: excelFile
                  ? "rgba(34,197,94,0.12)"
                  : "rgba(96,125,255,0.12)",
                border: excelFile
                  ? "2px solid rgba(34,197,94,0.5)"
                  : "2px dashed rgba(96,125,255,0.5)",
              }}
            >
              <span style={{ fontSize: 20, marginRight: 8 }}>
                {excelFile ? "✓" : "📊"}
              </span>
              {excelFile
                ? excelFile.name
                : `Choose ${selectedSlideDef?.excelLabel ?? "Forms Responses (.xlsx)"}`}
            </button>
          </div>

          {slideType === "cw_risk_assessment" && (
            <div style={styles.section}>
              <label style={styles.label}>Dashboard Data (.xlsx)</label>
              <input
                ref={rawInputRef}
                type="file"
                accept=".xlsx,.xls,.xlsm"
                onChange={(e) => setRawDataFile(e.target.files?.[0] ?? null)}
                disabled={isSubmitting}
                style={styles.visuallyHiddenFile}
                tabIndex={-1}
                aria-hidden={true}
              />
              <button
                type="button"
                onClick={() => rawInputRef.current?.click()}
                disabled={isSubmitting}
                style={{
                  ...styles.fileButton,
                  background: rawDataFile
                    ? "rgba(34,197,94,0.12)"
                    : "rgba(96,125,255,0.12)",
                  border: rawDataFile
                    ? "2px solid rgba(34,197,94,0.5)"
                    : "2px dashed rgba(96,125,255,0.5)",
                }}
              >
                <span style={{ fontSize: 20, marginRight: 8 }}>
                  {rawDataFile ? "✓" : "🧾"}
                </span>
                {rawDataFile ? rawDataFile.name : "Choose Dashboard Data (.xlsx)"}
              </button>
              <div style={styles.helperText}>
                Generates Table 1, Table 2, and a Pie Chart below for copy/paste.
              </div>

              <div style={{ marginTop: 14 }}>
                <label style={styles.label}>
                  Filter country (Work Location Country Desc)
                </label>
                <input
                  value={cwCountry}
                  onChange={(e) => setCwCountry(e.target.value)}
                  placeholder='e.g., "United States"'
                  disabled={isSubmitting}
                  style={styles.textInput}
                />
                <div style={styles.helperText}>
                  CW outputs will only include rows where Column I matches this
                  value.
                </div>
              </div>

              <div style={{ marginTop: 18 }}>
                <label style={styles.label}>Data Audit (.xlsx)</label>
                <input
                  ref={dataAuditInputRef}
                  type="file"
                  accept=".xlsx,.xls,.xlsm"
                  onChange={(e) =>
                    setDataAuditFile(e.target.files?.[0] ?? null)
                  }
                  disabled={isSubmitting}
                  style={styles.visuallyHiddenFile}
                  tabIndex={-1}
                  aria-hidden={true}
                />
                <button
                  type="button"
                  onClick={() => dataAuditInputRef.current?.click()}
                  disabled={isSubmitting}
                  style={{
                    ...styles.fileButton,
                    background: dataAuditFile
                      ? "rgba(34,197,94,0.12)"
                      : "rgba(96,125,255,0.12)",
                    border: dataAuditFile
                      ? "2px solid rgba(34,197,94,0.5)"
                      : "2px dashed rgba(96,125,255,0.5)",
                  }}
                >
                  <span style={{ fontSize: 20, marginRight: 8 }}>
                    {dataAuditFile ? "✓" : "🛡️"}
                  </span>
                  {dataAuditFile
                    ? dataAuditFile.name
                    : "Choose Data Audit (.xlsx)"}
                </button>
                <div style={styles.helperText}>
                  Runs the Data Audit rules, downloads a flagged workbook, and
                  writes the country-level summary into slide 3 placeholder [6].
                </div>
              </div>

              <div style={{ marginTop: 18 }}>
                <label style={styles.label}>Exceptions (.csv)</label>
                <input
                  ref={exceptionsInputRef}
                  type="file"
                  accept=".csv"
                  onChange={(e) =>
                    setExceptionsFile(e.target.files?.[0] ?? null)
                  }
                  disabled={isSubmitting}
                  style={styles.visuallyHiddenFile}
                  tabIndex={-1}
                  aria-hidden={true}
                />
                <button
                  type="button"
                  onClick={() => exceptionsInputRef.current?.click()}
                  disabled={isSubmitting}
                  style={{
                    ...styles.fileButton,
                    background: exceptionsFile
                      ? "rgba(34,197,94,0.12)"
                      : "rgba(96,125,255,0.12)",
                    border: exceptionsFile
                      ? "2px solid rgba(34,197,94,0.5)"
                      : "2px dashed rgba(96,125,255,0.5)",
                  }}
                >
                  <span style={{ fontSize: 20, marginRight: 8 }}>
                    {exceptionsFile ? "✓" : "🗂️"}
                  </span>
                  {exceptionsFile
                    ? exceptionsFile.name
                    : "Choose Exceptions (.csv)"}
                </button>

                <div style={{ marginTop: 14 }}>
                  <label style={styles.label}>Exceptions quarter(s) (Column D)</label>
                  <input
                    value={exceptionsQuarter}
                    onChange={(e) => setExceptionsQuarter(e.target.value)}
                    placeholder='e.g., "FY25Q1, FY25Q2, FY25Q3, FY25Q4"'
                    disabled={isSubmitting}
                    style={styles.textInput}
                  />
                  <div style={styles.helperText}>
                    Enter 1 to 4 comma-separated values. Each one must match
                    Exceptions Column D exactly (after trimming).
                  </div>
                </div>

                <div style={{ marginTop: 14 }}>
                  <label style={styles.label}>Exceptions country (Column F)</label>
                  <input
                    value={exceptionsCountry}
                    onChange={(e) => setExceptionsCountry(e.target.value)}
                    placeholder='e.g., "United States"'
                    disabled={isSubmitting}
                    style={styles.textInput}
                  />
                  <div style={styles.helperText}>
                    Matches Exceptions Column F exactly (after trimming). Output
                    writes into slide 3 placeholder [5].
                  </div>
                </div>
              </div>
            </div>
          )}
          </div>
        )}

        {slideType === "data_audit_export" && (
          <div key={resetKey}>
            <div style={styles.section}>
              <label style={styles.label}>Data Audit (.xlsx)</label>
              <input
                ref={dataAuditOnlyInputRef}
                type="file"
                accept=".xlsx,.xls,.xlsm"
                onChange={(e) => setDataAuditFile(e.target.files?.[0] ?? null)}
                disabled={isSubmitting}
                style={styles.visuallyHiddenFile}
                tabIndex={-1}
                aria-hidden={true}
              />
              <button
                type="button"
                onClick={() => dataAuditOnlyInputRef.current?.click()}
                disabled={isSubmitting}
                style={{
                  ...styles.fileButton,
                  background: dataAuditFile
                    ? "rgba(34,197,94,0.12)"
                    : "rgba(96,125,255,0.12)",
                  border: dataAuditFile
                    ? "2px solid rgba(34,197,94,0.5)"
                    : "2px dashed rgba(96,125,255,0.5)",
                }}
              >
                <span style={{ fontSize: 20, marginRight: 8 }}>
                  {dataAuditFile ? "✓" : "🛡️"}
                </span>
                {dataAuditFile
                  ? dataAuditFile.name
                  : "Choose Data Audit (.xlsx)"}
              </button>
              <div style={styles.helperText}>
                Runs the Data Audit rules and downloads the flagged records as an
                .xlsx file.
              </div>
            </div>
          </div>
        )}

        {error && <div style={styles.error}>{error}</div>}
        {successMsg && <div style={styles.success}>{successMsg}</div>}

        <button
          onClick={handleGenerate}
          disabled={!canSubmit}
          style={{
            ...styles.button,
            opacity: canSubmit ? 1 : 0.5,
            cursor: canSubmit ? "pointer" : "not-allowed",
          }}
        >
          {isSubmitting
            ? "Generating…"
            : slideType === "data_audit_export"
            ? "Run Audit & Download"
            : "Generate & Download"}
        </button>

        <button
          type="button"
          onClick={handleReset}
          disabled={isSubmitting}
          style={{
            ...styles.secondaryButton,
            opacity: isSubmitting ? 0.6 : 1,
            cursor: isSubmitting ? "not-allowed" : "pointer",
          }}
        >
          Start Over
        </button>

        <div style={styles.note}>
          This version runs fully in the browser.
        </div>

        {slideType === "cw_risk_assessment" && cwDash && (
          <div style={{ marginTop: 24 }}>
            <h2 style={{ margin: "0 0 12px", fontSize: 18 }}>
              CW Outputs (copy/paste)
            </h2>

            <div style={{ display: "grid", gap: 16 }}>
              <div>
                <div style={{ fontWeight: 700, marginBottom: 8 }}>
                  Table 1: Employee Type Summary
                </div>
                <HtmlTable grid={cwDash.table1} />
              </div>

              <div>
                <div style={{ fontWeight: 700, marginBottom: 8 }}>
                  Table 2: Pivot (Employee Type × Group J)
                </div>
                <div style={{ overflowX: "auto" }}>
                  <HtmlTable grid={cwDash.table2} />
                </div>
              </div>

              <div>
                <div style={{ fontWeight: 700, marginBottom: 8 }}>Pie Chart</div>
                <PieCanvas dash={cwDash} />
              </div>
            </div>

            <div
              style={{
                marginTop: 12,
                color: "#b8b8c7",
                fontSize: 13,
                lineHeight: 1.35,
              }}
            >
              Tip: copy a table and paste into PowerPoint. For the pie, right-click
              the chart and copy/save the image.
            </div>
          </div>
        )}
      </div>
    </main>
  );
}

/**
 * -----------------------------
 * UI HELPERS
 * -----------------------------
 */

function HtmlTable({ grid }: { grid: string[][] }) {
  if (!grid?.length) return null;
  const [header, ...body] = grid;
  if (!header) return null;

  return (
    <table
      style={{
        width: "100%",
        borderCollapse: "collapse",
        background: "#0e0e16",
        border: "1px solid #2b2b3f",
        borderRadius: 12,
        overflow: "hidden",
      }}
    >
      <thead>
        <tr>
          {header.map((h, i) => (
            <th
              key={i}
              style={{
                textAlign: "left",
                padding: "10px 12px",
                borderBottom: "1px solid #2b2b3f",
                background: "#12121a",
                fontWeight: 700,
                fontSize: 13,
                whiteSpace: "nowrap",
              }}
            >
              {h}
            </th>
          ))}
        </tr>
      </thead>
      <tbody>
        {body.map((row, r) => (
          <tr key={r}>
            {row.map((cell, c) => (
              <td
                key={c}
                style={{
                  padding: "10px 12px",
                  borderBottom: "1px solid #2b2b3f",
                  fontSize: 13,
                  color: "#f4f4f5",
                  whiteSpace: "nowrap",
                }}
              >
                {cell}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

function PieCanvas({
  dash,
}: {
  dash: { pieTitle: string; pieLabels: string[]; pieValues: number[] };
}) {
  const ref = React.useRef<HTMLCanvasElement | null>(null);

  React.useEffect(() => {
    if (!ref.current) return;
    renderPieChartToCanvas(
      ref.current,
      dash.pieTitle,
      dash.pieLabels,
      dash.pieValues
    );
  }, [dash]);

  return (
    <canvas
      ref={ref}
      width={900}
      height={520}
      style={{
        width: "100%",
        maxWidth: 900,
        borderRadius: 12,
        border: "1px solid #2b2b3f",
        background: "#fff",
      }}
    />
  );
}

/**
 * -----------------------------
 * RAW DATA HELPERS
 * -----------------------------
 */

const BUSINESS_LVL1_DESC_TO_CODE: Record<string, string> = {
  "Communications Technology Group": "CME",
  "Global Marketing": "CMP",
  "Networking": "EDG",
  "HPE Stranded L2": "EGR",
  "Enterprise Services": "ESHP",
  "Executive Office": "EXE",
  "WW Finance": "FIN",
  "HPE Financial Services": "FSHP",
  "HPE Operations": "GBO",
  "Global IT": "GIT",
  "Hybrid Cloud": "GLDV",
  "HPE Go to Market": "GOM",
  "Human Resources": "HR",
  OLAA: "LEGO",
  "OTHER - Finance Only": "OTH",
  OTHER: "OTHS",
  "Printing and Personal System": "PPSG",
  Servers: "SVRS",
  "LEGACY-Enterprise Business-TSG": "TSG",
  Unknown: "UNK",
};

function norm(s: string) {
  return String(s ?? "")
    .replace(/\u00A0/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

const BUSINESS_LVL1_DESC_TO_CODE_NORM: Record<string, string> =
  Object.fromEntries(
    Object.entries(BUSINESS_LVL1_DESC_TO_CODE).map(([desc, code]) => [
      norm(desc),
      code,
    ])
  );

function sheetToRawRows(ws: XLSX.WorkSheet): RawRow[] {
  const aoa = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, raw: true, defval: "" });
  if (!aoa.length) return [];

  const headers = (aoa[0] ?? []).map((h: any) => norm(String(h)));
  const col = (name: string) => {
    const i = headers.indexOf(norm(name));
    if (i < 0) throw new Error(`Dashboard Data is missing column "${name}".`);
    return i;
  };

  const iDate    = col("Report Date");
  const iCount   = col("Worker Count");
  const iEmpType = col("Worker Reg / Temp Desc"); // or "Per Type Desc" (see question below)
  const iGroupF  = col("Per Type Desc");
  const iCountry = col("Work Location Country Desc");
  const iBizLvl1 = col("Business Lvl 1 (Group) Desc");

  const data = aoa.slice(1);

  // Keep only the most recent Report Date snapshot
  const toTime = (v: any) => {
    const d = parseExcelDate(v);
    return d ? d.getTime() : -Infinity;
  };
  const latest = Math.max(...data.map((r) => toTime(r[iDate])));
  const current = data.filter((r) => toTime(r[iDate]) === latest);

  return current
    .map((r) => {
      const count = Number(r[iCount] ?? 0);
      const rawGroupJDesc = String(r[iBizLvl1] ?? "").trim();
      return {
        count: Number.isFinite(count) ? count : 0,
        employeeType: String(r[iEmpType] ?? "").trim() || "N/A",
        groupF: String(r[iGroupF] ?? "").trim() || "N/A",
        groupJ: BUSINESS_LVL1_DESC_TO_CODE_NORM[norm(rawGroupJDesc)] ?? (rawGroupJDesc || "N/A"),
        workLocationCountryDesc: String(r[iCountry] ?? "").trim() || "N/A",
      };
    })
    .filter((r) => r.workLocationCountryDesc !== "N/A" || r.count !== 0);
}

function groupSum(rows: RawRow[], key: keyof RawRow) {
  const m = new Map<string, number>();
  for (const r of rows) {
    const k = String(r[key] ?? "N/A");
    m.set(k, (m.get(k) ?? 0) + (r.count ?? 0));
  }
  return Array.from(m.entries()).map(([k, v]) => ({ key: k, value: v }));
}

function pivot(rows: RawRow[]) {
  const rowKeys = Array.from(new Set(rows.map((r) => r.employeeType))).sort();
  const colKeys = Array.from(new Set(rows.map((r) => r.groupJ))).sort();

  const data = new Map<string, Map<string, number>>();
  for (const rk of rowKeys) {
    data.set(rk, new Map(colKeys.map((ck) => [ck, 0])));
  }

  for (const r of rows) {
    const rowMap = data.get(r.employeeType);
    if (!rowMap) continue;
    rowMap.set(r.groupJ, (rowMap.get(r.groupJ) ?? 0) + r.count);
  }

  return { rowKeys, colKeys, data };
}

/**
 * -----------------------------
 * DATA AUDIT HELPERS
 * -----------------------------
 */

const COL_COUNTRY = "Work Location Country Desc";
const COL_CWTYPE = "CW TYPE";
const COL_JOBTITLE = "Contingent Job Title";
const COL_SUPPLIER_AC = "Provider ID";
const COL_SUPPLIER_AD = "Provider Desc";
const COL_BEGIN = "Contract Begin Date";
const COL_END = "Contract Expected End Date";
const COL_AGE = "Age";
const COL_LOA_FLAG = "LOA Replacement";

const SEV_ORDER: Record<AuditSeverity, number> = {
  "": 0,
  MANUAL_REVIEW: 1,
  ERROR: 2,
};

const SUPPLIER_FUZZY_NOT_ALLOWED = ["iss", "securitas"];

const AC_ANY_COUNTRIES = new Set([
  "costa rica",
  "chile",
  "qatar",
  "russian federation",
  "indonesia",
  "thailand",
]);

const AC_ANY_MANUAL_COUNTRIES = new Set([
  "spain",
  "korea",
]);

const AC_LENGTH_THRESHOLDS: Record<string, string> = {
  argentina: ">12 months",
  brazil: ">270 days",
  colombia: ">12 months",
  peru: ">12 months",
  belgium: ">12 months",
  germany: ">18 months",
  greece: ">36 months",
  hungary: ">60 months",
  italy: ">24 months",
  norway: ">48 months",
  portugal: ">24 months",
  slovakia: ">24 months",
  "south africa": ">24 months",
  china: ">72 months",
  philippines: ">5 months",
  vietnam: ">12 months",
  israel: ">9 months",
  luxembourg: ">12 months",
  poland: ">18 months",
  turkey: ">24 months",
};

const AC_LENGTH_MANUAL = new Set([
  "israel",
  "luxembourg",
  "poland",
  "turkey",
]);

function normStr(v: any): string {
  return String(v ?? "").trim().toLowerCase();
}

function toBoolLike(v: any): boolean {
  const x = normStr(v);
  return ["true", "t", "yes", "y", "1"].includes(x);
}

function containsFuzzy(value: unknown, keywords: string[]): boolean {
  const v = normStr(value);
  return keywords.some((k) => v.includes(k));
}

function normalizeCwType(v: any): string {
  const x = normStr(v);
  if (x === "ac" || x === "agency contractor") return "AC";
  if (x === "osc" || x === "outsourced service contractor") return "OSC";
  return String(v ?? "").trim().toUpperCase();
}

function parseExcelDate(value: any): Date | null {
  if (value instanceof Date && !isNaN(value.getTime())) return value;

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed?.y && parsed?.m && parsed?.d) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  const d = new Date(value);
  return isNaN(d.getTime()) ? null : d;
}

function daysBetween(a: Date | null, b: Date | null): number | null {
  if (!a || !b) return null;
  return Math.floor((b.getTime() - a.getTime()) / 86400000);
}

function parseThresholdToDays(input: string): number | null {
  const s = normStr(input).replace(/^>/, "").trim();
  const m = s.match(/^(\d+(?:\.\d+)?)\s*(day|days|month|months|year|years)$/);
  if (!m) return null;

  const n = Number(m[1]);
  const unit = m[2];
  if (unit.startsWith("day")) return n;
  if (unit.startsWith("month")) return n * 30.4375;
  if (unit.startsWith("year")) return n * 365.25;
  return null;
}

function addAuditReason(
  row: AuditWorkingRow,
  reason: string,
  severity: AuditSeverity
) {
  if (!reason) return;
  if (!row._reasons.includes(reason)) row._reasons.push(reason);

  if (SEV_ORDER[severity] > SEV_ORDER[row._severity]) {
    row._severity = severity;
  }
}

function ensureAuditRequiredColumns(rows: Record<string, any>[]) {
  const required = [
  COL_COUNTRY,
  COL_CWTYPE,
  COL_JOBTITLE,
  COL_SUPPLIER_AC,
  COL_SUPPLIER_AD,
  COL_BEGIN,
  COL_END,
];

  if (!rows.length) {
    throw new Error("Data Audit workbook is empty.");
  }

  const available = new Set(Object.keys(rows[0] ?? {}));
  const missing = required.filter((c) => !available.has(c));

  if (missing.length) {
    throw new Error(
      "Data Audit workbook is missing required columns: " + missing.join(", ")
    );
  }
}

function runDataAudit(
  inputRows: Record<string, any>[],
  targetCountry: string
): AuditRunResult {
  ensureAuditRequiredColumns(inputRows);

  const workingRows: AuditWorkingRow[] = inputRows.map((r) => {
    const begin = parseExcelDate(r[COL_BEGIN]);
    const end = parseExcelDate(r[COL_END]);
    const durationDays = daysBetween(begin, end);

    const ageRaw = r[COL_AGE];
    const ageVal =
      ageRaw === "" || ageRaw == null || Number.isNaN(Number(ageRaw))
        ? null
        : Number(ageRaw);

    return {
  ...r,
  _country: normStr(r[COL_COUNTRY]),
  _supplier_ac: normStr(r[COL_SUPPLIER_AC]),
  _supplier_ad: normStr(r[COL_SUPPLIER_AD]),
  _jobtitle: normStr(r[COL_JOBTITLE]),
  _cw_type: normalizeCwType(r[COL_CWTYPE]),
  _begin: begin,
  _end: end,
  _duration_days: durationDays,
  _duration_months: durationDays == null ? null : durationDays / 30.4375,
  _age: ageVal,
  _loa_replacement: toBoolLike(r[COL_LOA_FLAG]),
  _reasons: [],
  _severity: "",
};
  });

for (const row of workingRows) {
  const country = row._country;
  const cwType = row._cw_type;
  const supplierAC = row._supplier_ac;
  const supplierAD = row._supplier_ad;
  const jobTitle = row._jobtitle;
  const durationDays = row._duration_days;

  if (row._begin && row._end && durationDays != null && durationDays < 0) {
    addAuditReason(
      row,
      "Date rule: Contract Expected End Date is earlier than Contract Begin Date",
      "ERROR"
    );
  }

  // Mexico rules
  if (country === "mexico" && cwType === "AC") {
    addAuditReason(row, "Mexico: AC not allowed", "ERROR");
  }

  if (country === "mexico" && cwType === "OSC") {
    addAuditReason(row, "Mexico: OSC not allowed", "ERROR");
  }

  if (country === "mexico" && cwType === "MEXICO SPECIALIZED SUPPLIERS") {
    addAuditReason(
      row,
      "Mexico: Mexico Specialized Suppliers not allowed",
      "ERROR"
    );
  }

  // Country-wide AC bans
  if (AC_ANY_COUNTRIES.has(country) && cwType === "AC") {
    addAuditReason(row, "Country policy: AC not allowed", "ERROR");
  }

  // Country-wide AC manual review
  if (AC_ANY_MANUAL_COUNTRIES.has(country) && cwType === "AC") {
    addAuditReason(
      row,
      "Country policy: AC requires manual review",
      "MANUAL_REVIEW"
    );
  }

  // Duration-based AC rules
  const thresholdText = AC_LENGTH_THRESHOLDS[country];
  if (cwType === "AC" && thresholdText && durationDays != null) {
    const limitDays = parseThresholdToDays(thresholdText);

    if (limitDays != null && durationDays > limitDays) {
      const sev: AuditSeverity = AC_LENGTH_MANUAL.has(country)
        ? "MANUAL_REVIEW"
        : "ERROR";

      addAuditReason(
        row,
        `${String(row[COL_COUNTRY] ?? "").trim()}: AC exceeds ${thresholdText
          .replace(/^>/, "")
          .trim()}`,
        sev
      );
    }
  }

  // Job title rule
  if (cwType === "OSC" && containsFuzzy(jobTitle, ["assistant"])) {
    addAuditReason(
      row,
      "Job title restriction: Assistant not allowed for OSC",
      "ERROR"
    );
  }

  // Supplier rule using columns AC + AD
  const restrictedSupplier =
    containsFuzzy(supplierAC, SUPPLIER_FUZZY_NOT_ALLOWED) ||
    containsFuzzy(supplierAD, SUPPLIER_FUZZY_NOT_ALLOWED);

  if (cwType === "AC" && restrictedSupplier) {
    addAuditReason(
      row,
      "Supplier restriction: ISS / Securitas not allowed for AC",
      "ERROR"
    );
  }
}

  const flaggedRows = workingRows.filter((r) => r._reasons.length > 0);

  const exportRows = flaggedRows.map((r) => ({
    ...stripAuditHelpers(r),
    Reason: r._reasons.join(" | "),
    Severity: r._severity,
    Contract_Duration_Days: r._duration_days ?? "",
    Contract_Duration_Months:
      r._duration_months == null ? "" : Number(r._duration_months.toFixed(2)),
  }));

  const target = normStr(targetCountry);
  const matching = flaggedRows.filter((r) => r._country === target);

  const uniqueReasons = Array.from(
    new Set(
      matching
        .flatMap((r) => r._reasons)
        .map((x) => x.trim())
        .filter(Boolean)
    )
  ).sort((a, b) => a.localeCompare(b));

  const summary =
    matching.length === 0
      ? `0 flagged data audit records for ${targetCountry}.`
      : `${matching.length} flagged data audit record${
          matching.length === 1 ? "" : "s"
        } for ${targetCountry}: ${uniqueReasons.join(", ")}`;

  return {
    flaggedRows,
    exportRows,
    summary,
  };
}

function stripAuditHelpers(row: AuditWorkingRow): Record<string, any> {
  const out: Record<string, any> = {};
  for (const [k, v] of Object.entries(row)) {
    if (!k.startsWith("_")) out[k] = v;
  }
  return out;
}

/**
 * -----------------------------
 * GENERAL HELPERS
 * -----------------------------
 */

function renderPieChartToCanvas(
  canvas: HTMLCanvasElement,
  title: string,
  labels: string[],
  values: number[]
) {
  const ctx = canvas.getContext("2d");
  if (!ctx) return;

  const width = canvas.width;
  const height = canvas.height;

  ctx.clearRect(0, 0, width, height);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = "#111827";
  ctx.font = "bold 18px Arial";
  ctx.fillText(title, 16, 28);

  const total = values.reduce((s, v) => s + v, 0) || 1;

  const cx = 220;
  const cy = 260;
  const r = 140;

  const palette = [
    "#2563eb",
    "#16a34a",
    "#f59e0b",
    "#dc2626",
    "#7c3aed",
    "#0891b2",
    "#111827",
  ];

  let angle = -Math.PI / 2;
  values.forEach((v, i) => {
    const slice = (v / total) * Math.PI * 2;
    const color = palette[i % palette.length] ?? "#2563eb";

    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, angle, angle + slice);
    ctx.closePath();
    ctx.fillStyle = color;
    ctx.fill();
    angle += slice;
  });

  ctx.font = "14px Arial";
  let y = 70;
  for (let i = 0; i < Math.min(labels.length, 12); i++) {
    const pct = ((values[i] / total) * 100).toFixed(1);
    const legendColor = palette[i % palette.length] ?? "#2563eb";
    ctx.fillStyle = legendColor;
    ctx.fillRect(420, y - 12, 14, 14);
    ctx.fillStyle = "#111827";
    ctx.fillText(`${labels[i]} — ${pct}% (${Math.round(values[i])})`, 440, y);
    y += 24;
  }
}

/**
 * Deck order → zip path for each slide (e.g. after insert/reorder, slide 5 may be
 * ppt/slides/slide7.xml). Mapping keys are 1-based indices in the user's deck.
 */
function resolvePresentationSlidePathsSync(
  presentationXml: string,
  relsXml: string
): string[] {
  const relIdToTarget = new Map<string, string>();
  const relsDoc = new DOMParser().parseFromString(relsXml, "application/xml");
  const relEls = relsDoc.getElementsByTagName("Relationship");
  for (let i = 0; i < relEls.length; i++) {
    const el = relEls[i];
    const id = el.getAttribute("Id");
    const target = el.getAttribute("Target");
    const mode = el.getAttribute("TargetMode");
    if (!id || !target || mode === "External") continue;
    relIdToTarget.set(id, target);
  }

  const presDoc = new DOMParser().parseFromString(
    presentationXml,
    "application/xml"
  );
  const NS_P =
    "http://schemas.openxmlformats.org/presentationml/2006/main";
  const sldIdLst = presDoc.getElementsByTagNameNS(NS_P, "sldIdLst")[0];
  if (!sldIdLst) return [];

  let sldIds = sldIdLst.getElementsByTagNameNS(NS_P, "sldId");
  const sldIdArr =
    sldIds.length > 0
      ? Array.from(sldIds)
      : Array.from(sldIdLst.getElementsByTagName("sldId"));

  const out: string[] = [];
  for (const node of sldIdArr) {
    const rid =
      node.getAttribute("r:id") ??
      node.getAttributeNS(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "id"
      );
    if (!rid) continue;
    const target = relIdToTarget.get(rid);
    if (!target) continue;

    let t = target.replace(/^\.\//, "").replace(/^\.\.\//, "");
    if (t.startsWith("/")) t = t.slice(1);
    const fullPath = t.startsWith("ppt/") ? t : `ppt/${t}`;
    out.push(fullPath);
  }
  return out;
}

async function resolvePresentationSlidePaths(zip: JSZip): Promise<string[]> {
  const presFile = zip.file("ppt/presentation.xml");
  const relsFile = zip.file("ppt/_rels/presentation.xml.rels");
  if (!presFile || !relsFile) return [];
  try {
    const presentationXml = await presFile.async("string");
    const relsXml = await relsFile.async("string");
    return resolvePresentationSlidePathsSync(presentationXml, relsXml);
  } catch {
    return [];
  }
}

function getGenerateSuccessMessage(slideType: SlideTypeId): string {
  if (slideType === "data_audit_export") {
    return "Generated! Your flagged Data Audit workbook should download automatically.";
  }
  if (slideType === "cw_risk_assessment") {
    return "Generated! Your PPT download should start automatically. The flagged Data Audit workbook should download too.";
  }
  return "Generated! Your PPT download should start automatically.";
}

function escapeXml(s: string) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function downloadBlob(blob: Blob, filename: string) {
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.URL.revokeObjectURL(url);
}

function sanitizeFilename(s: string) {
  return String(s ?? "")
    .trim()
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "_")
    .replace(/\s+/g, "_");
}

function parseCsvToRows(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  const pushField = () => {
    row.push(field);
    field = "";
  };

  const pushRow = () => {
    rows.push(row);
    row = [];
  };

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (ch === '"') {
      const next = text[i + 1];
      if (inQuotes && next === '"') {
        field += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (!inQuotes && ch === ",") {
      pushField();
      continue;
    }

    if (!inQuotes && (ch === "\n" || ch === "\r")) {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      pushField();
      pushRow();
      continue;
    }

    field += ch;
  }

  pushField();
  pushRow();

  return rows.map((r) => r.map((c) => String(c ?? "")));
}

const styles: Record<string, React.CSSProperties> = {
  visuallyHiddenFile: {
    position: "absolute",
    left: 0,
    top: 0,
    width: 1,
    height: 1,
    padding: 0,
    margin: 0,
    overflow: "hidden",
    clipPath: "inset(50%)",
    whiteSpace: "nowrap",
    border: 0,
    opacity: 0,
  },
  page: {
    minHeight: "100vh",
    display: "grid",
    placeItems: "center",
    padding: 24,
    fontFamily:
      "ui-sans-serif, system-ui, -apple-system, Segoe UI, Roboto, Arial",
    background: "#0b0b10",
    color: "#f4f4f5",
  },
  card: {
    width: "min(720px, 100%)",
    background: "#12121a",
    border: "1px solid #232334",
    borderRadius: 16,
    padding: 24,
    boxShadow: "0 10px 30px rgba(0,0,0,0.35)",
  },
  h1: { margin: 0, fontSize: 28, letterSpacing: -0.3 },
  sub: {
    marginTop: 8,
    marginBottom: 20,
    color: "#b8b8c7",
    lineHeight: 1.4,
  },
  section: { marginBottom: 16, position: "relative" },
  label: { display: "block", marginBottom: 8, fontWeight: 600 },
  helperText: {
    marginTop: 8,
    color: "#b8b8c7",
    fontSize: 13,
    lineHeight: 1.3,
  },
  select: {
    width: "100%",
    padding: "10px 12px",
    borderRadius: 10,
    border: "1px solid #2b2b3f",
    background: "#0e0e16",
    color: "#f4f4f5",
  },
  textInput: {
    width: "100%",
    padding: "10px 12px",
    borderRadius: 10,
    border: "1px solid #2b2b3f",
    background: "#0e0e16",
    color: "#f4f4f5",
  },
  fileButton: {
    width: "100%",
    padding: "16px 14px",
    borderRadius: 10,
    border: "2px dashed #2b2b3f",
    background: "#0e0e16",
    color: "#f4f4f5",
    fontWeight: 500,
    cursor: "pointer",
    transition: "all 0.2s ease",
    display: "flex",
    alignItems: "center",
    justifyContent: "flex-start",
    fontSize: 14,
  },
  error: {
    padding: 12,
    borderRadius: 12,
    background: "rgba(239,68,68,0.12)",
    border: "1px solid rgba(239,68,68,0.3)",
    color: "#fecaca",
    marginBottom: 12,
  },
  success: {
    padding: 12,
    borderRadius: 12,
    background: "rgba(34,197,94,0.12)",
    border: "1px solid rgba(34,197,94,0.3)",
    color: "#bbf7d0",
    marginBottom: 12,
  },
  button: {
    width: "100%",
    padding: "12px 14px",
    borderRadius: 12,
    border: "1px solid #2b2b3f",
    background: "#1a1a27",
    color: "#f4f4f5",
    fontWeight: 700,
  },
  secondaryButton: {
    width: "100%",
    padding: "12px 14px",
    borderRadius: 12,
    border: "1px solid #2b2b3f",
    background: "transparent",
    color: "#f4f4f5",
    fontWeight: 700,
    marginTop: 10,
  },
  note: { marginTop: 16, fontSize: 14, color: "#b8b8c7", lineHeight: 1.4 },
};
