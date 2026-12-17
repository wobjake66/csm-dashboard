import React, { useState, useEffect } from "react";
const imgCrushingIt  = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/crushing_it.png";
const imgAlmostThere = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/almost_there.png";
const imgNeedsLove   = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/needs_love.png";
const imgLegend      = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/legend_status.png";
const imgWinningYesterday = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/winning_yesterday.png";
const imgNotQuiteYesterday = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/not_quite_yesterday.png";
import * as XLSX from "xlsx";
const imgCauldron = "https://raw.githubusercontent.com/wobjake66/csm-dashboard/main/success%20cauldron.png";

const PIN = "thryv2026";
const PIN_KEY  = "csm_pin_v1";
const FONT_KEY = "csm_font_v1";

const CSV_REV     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1721544342&single=true&output=csv"; // live JotForm sync — historical, kept permanently even after the Q4 switch to Microsoft Forms
const CSV_NEW_REV = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1005682208&single=true&output=csv"; // "New Revenue" tab — Microsoft Forms submissions starting Q4 2026, see translateNewRevenueForm
const CSV_EMAIL   = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=0&single=true&output=csv";
const CSV_CAD     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1973544046&single=true&output=csv";
const CSV_DUE     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=341836664&single=true&output=csv";
const CSV_ONTIME  = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=459845057&single=true&output=csv";
const CSV_CER_ASSIGNED  = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=35918390&single=true&output=csv";
// TODO: replace gid=1626604952 once the "No Activity" tab is published to web —
// same publish-to-web CSV pattern as every other source on this page. Columns
// expected (from the real upload validated Sept 2026): "Onboarding Form Owner",
// "Account", "Enterprise ID", "Status", "Days Since Last Call", "Form Aging
// (Days)", "CER Cadence", "Final". Company-wide export — gets filtered down to
// our roster the same way every other CER/FI source on this page already is.
const CSV_NO_ACTIVITY = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=545382603&single=true&output=csv"; // "CER No Activity" tab, confirmed correct via direct browser download (Sept 2026) — this assistant's own web_fetch tool couldn't independently verify it in-conversation (kept resolving to a different, earlier-fetched gid on the same base document), but the user's own download showed exactly the expected columns/data. The real app fetches fresh from each user's browser and isn't affected by that tool limitation.
const CSV_CER_COMPLETED = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=971524149&single=true&output=csv";
const CSV_CADENCE_FULL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=238173739&single=true&output=csv";
const CSV_SKIPPED = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1238903633&single=true&output=csv"; // prior-day skipped cadences
const CSV_HISTORY = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=162960918&single=true&output=csv";
const CSV_BOB     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=729347262&single=true&output=csv"; // book of business billing
const CSV_BOB_DET = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=873304103&single=true&output=csv"; // book of business detail
const CSV_BOB_ADJ = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=806795688&single=true&output=csv"; // bob_adjustments (form submission log)
// Q3 BOB tracking tabs
// bob_q3_current = where you paste the fresh BOB report (input, not read by dashboard)
// bob_q3_results = CSM-level rollup written by Apps Script (read by dashboard)
// bob_q3_log     = append-only change log (read by dashboard)
const CSV_Q3_CUR     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=549601512&single=true&output=csv";  // bob_q3_current account level
const CSV_DOMO_BOQ   = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=40086456&single=true&output=csv";   // Domo_bob_q3_boq (fresh Domo export, multi-L2-row per EID)
const CSV_Q3_SUPP    = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=653676072&single=true&output=csv"; // bob_q3_supplemental (secondary SF revenue report, no CSM column)
const CSV_Q2_DOMO_BOQ = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=401552480&single=true&output=csv"; // bob_q2_final — finalized Q2 account-level BOQ+current in one sheet
const CSV_CALLS   = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=466716688&single=true&output=csv"; // calls history (raw bookings export)
const CSV_QA_MC   = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1435312575&single=true&output=csv"; // MC Activation QA
const CSV_QA_SS   = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=2091285368&single=true&output=csv"; // Setup & Strategy QA
const CSV_BC_CHURN= "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=295771282&single=true&output=csv"; // BC churn by coach/rep
const CSV_SCC_CHURN = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTyJal8aVZyNXSU7kdYxA9M0TUQvy9iD49Y9I051DdUcI_bgsPQHkJKUFqorZlCx2hx2T3P4uTSANFd/pub?gid=0&single=true&output=csv"; // SCC Churn — Strategic Content Creation churn log
const CSV_FI = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1693409175&single=true&output=csv"; // FIs Needing Action — raw Fulfillment Items export
const CSV_Q3_SF_BOQ     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=2070967409&single=true&output=csv"; // Q3 BoQ — per-L2-line beginning-of-quarter revenue, sum by EID. This is a genuinely distinct tab from CSV_DOMO_BOQ (an earlier version accidentally reused CSV_DOMO_BOQ's gid — fixed now).
const CSV_Q3_SF_CURRENT = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=2052442781&single=true&output=csv"; // Current SaaS Revenue — fresh Salesforce pull, account-level. NOTE: values are in local currency (USD/AUD/NZD), NOT FX-converted.
// New billing-based Q3 BoB source (Sept 2026) — replaces the SF-based join
// above as the intended long-term source of truth, per-account-per-L2-line
// with real monthly revenue (Beginning of Quarter, Month 1/2/3 Revenue).
// Built as an ADDITIONAL tab for now, not a replacement — see renderBillingBoB.
const CSV_Q3_BILLING_DETAIL  = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1148155602&single=true&output=csv";
const CSV_Q3_BILLING_ROSTER  = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1308635513&single=true&output=csv"; // full account roster (every account regardless of activity) — needed alongside CSV_Q3_BILLING_DETAIL's change-events to know the book's true total size
const CSV_Q3_BILLING_SUMMARY = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=519194419&single=true&output=csv"; // per-CSM monthly revenue + retention %, source's own pre-computed figures — see renderMonthlyBreakout
const CSV_Q3_BILLING_MOVEMENT = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=985056147&single=true&output=csv"; // per-CSM monthly Increase/Decrease/Cancel breakdown, source's own pre-computed figures — see renderMonthlyBreakout
// Q3 FINAL BoB — Domo "CSM B o B - Detail Table" export, one row per product line (L2/L3) per account.
// Columns: CSM Coach, CSM Name, Enterprise ID, Account Name, L2, L3, L2 Beginning of Quarter Amount, L2 End of Quarter, L2 Retention %.
const CSV_Q3_FINAL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1626604952&single=true&output=csv";
// Newell Godwin's team (Keap book) lives on its own three tabs, in the same formats as the Current Quarter tabs:
// detail = same columns as "Current Quarter Detail"; summary = same as "Current Quarter Summary";
// I/D/C = account-level rows with Increase / Decrease / Cancel columns, rolled up per CSM below.
const CSV_KEAP_DETAIL  = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=248583905&single=true&output=csv";
const CSV_KEAP_IDC     = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=285186377&single=true&output=csv";
const CSV_KEAP_SUMMARY = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=754281339&single=true&output=csv";
const CSV_TALK_TIME = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1897779098&single=true&output=csv"; // daily-overwrite talk time export, pivot-style (agent header row followed by daily detail rows) — see mapTalkTime
// ── Cadence, sourced directly from Salesforce (Sept 2026) ──────────────────
// This is a ONE-TIME STATIC SNAPSHOT, not a live connection. The deployed
// React app has no way to authenticate to Salesforce on its own (it is a
// static site with no backend, unlike Google Sheets which offers a public,
// anonymous "publish to web" CSV endpoint) — this data was pulled via
// Anthropic'''s Salesforce MCP connector in a Claude conversation, processed,
// matched against ROSTER/NAME_NORM, and hand-embedded here. It will not
// update on its own. Scoped to Cadence__r.Name LIKE '%CSM%' (excluding
// other departments that share the same Conquer/DS_Packages platform), open
// touchpoints (org-wide) matched the live Google Sheets export almost
// exactly (2,891 here vs 2,926 in the Sheets-based Cadence tab) as a
// cross-check. See the new_book_of_business exploration for the equivalent
// (currently blocked-on-scale) effort for Book of Business via Domo.
const CADENCE_SF_SNAPSHOT = [
  {n:"Adam Murphy",assigned:1,due:0,completed:1,open:0,overdue:0},
  {n:"Alejandro Rodriguez-Medina",assigned:184,due:2,completed:159,open:25,overdue:0},
  {n:"Alvin Cole",assigned:3,due:0,completed:3,open:0,overdue:0},
  {n:"Anthony Yen",assigned:83,due:1,completed:48,open:19,overdue:0},
  {n:"Ashley Shaffer",assigned:315,due:6,completed:230,open:84,overdue:1},
  {n:"Ashley Vasquez Mena",assigned:76,due:5,completed:53,open:21,overdue:0},
  {n:"Chelsea Dingus",assigned:77,due:0,completed:57,open:11,overdue:0},
  {n:"Damita Hill",assigned:71,due:7,completed:41,open:22,overdue:1},
  {n:"Darling Danais Santos Taveras",assigned:6,due:0,completed:3,open:3,overdue:0},
  {n:"Dave Crisler",assigned:87,due:0,completed:51,open:26,overdue:4},
  {n:"Deivis Pena",assigned:117,due:5,completed:85,open:32,overdue:1},
  {n:"Dorka Frias Lantigua",assigned:110,due:3,completed:81,open:28,overdue:2},
  {n:"Elianny Tena Antigua",assigned:74,due:0,completed:40,open:30,overdue:8},
  {n:"Ellise Payne",assigned:48,due:0,completed:24,open:22,overdue:4},
  {n:"Felix Caba Jimenez",assigned:45,due:1,completed:19,open:21,overdue:2},
  {n:"Florence Francois Nova",assigned:61,due:1,completed:41,open:19,overdue:1},
  {n:"Heidi Torres Uribe",assigned:69,due:0,completed:51,open:18,overdue:0},
  {n:"Indu Vijay",assigned:39,due:1,completed:16,open:23,overdue:6},
  {n:"Irina Larianni Molina Molina",assigned:79,due:1,completed:54,open:23,overdue:0},
  {n:"Ironelis Cabrera Bautista",assigned:4,due:0,completed:3,open:1,overdue:0},
  {n:"Jaelene Alejo Rodriguez",assigned:3,due:0,completed:3,open:0,overdue:0},
  {n:"Jathzelyn Elizabeth Fortuna Paulino",assigned:65,due:3,completed:42,open:18,overdue:0},
  {n:"Jennifer Koly",assigned:4,due:0,completed:3,open:1,overdue:1},
  {n:"Johnny Cornielle",assigned:102,due:2,completed:66,open:30,overdue:8},
  {n:"Joseph Guillermo Carmona Garcia",assigned:1136,due:2,completed:702,open:422,overdue:1},
  {n:"Juan Liberato",assigned:74,due:3,completed:30,open:34,overdue:22},
  {n:"Juan Sanchez",assigned:3,due:0,completed:3,open:0,overdue:0},
  {n:"Karen Capellan Tavarez",assigned:123,due:4,completed:95,open:28,overdue:0},
  {n:"Karissa Hernandez",assigned:268,due:4,completed:180,open:79,overdue:4},
  {n:"Karmita Turner",assigned:179,due:1,completed:79,open:84,overdue:33},
  {n:"Katelyn Ankrom",assigned:163,due:0,completed:96,open:67,overdue:41},
  {n:"Kellie Lester",assigned:108,due:4,completed:84,open:22,overdue:0},
  {n:"Kennedy Sanchez",assigned:35,due:1,completed:19,open:13,overdue:1},
  {n:"Kim McDonald",assigned:0,due:0,completed:0,open:0,overdue:0},
  {n:"Kyle Dye",assigned:225,due:0,completed:120,open:105,overdue:0},
  {n:"Libby Booher",assigned:118,due:0,completed:43,open:75,overdue:32},
  {n:"Lisbeth Gruning Soriano",assigned:4,due:0,completed:3,open:1,overdue:0},
  {n:"Luis Aguasvivas Peralta",assigned:86,due:3,completed:48,open:26,overdue:1},
  {n:"Marco Tovar",assigned:2,due:0,completed:2,open:0,overdue:0},
  {n:"Mark Velazquez",assigned:226,due:2,completed:151,open:73,overdue:8},
  {n:"Matt Daly",assigned:34,due:0,completed:16,open:14,overdue:13},
  {n:"Matthew Reedy",assigned:3,due:0,completed:3,open:0,overdue:0},
  {n:"Michael Furlong",assigned:36,due:1,completed:18,open:15,overdue:0},
  {n:"Misti Dixon",assigned:113,due:0,completed:40,open:73,overdue:24},
  {n:"Misty Decatur",assigned:49,due:0,completed:41,open:8,overdue:0},
  {n:"MJ Brielmann",assigned:329,due:7,completed:234,open:86,overdue:2},
  {n:"Nikita Siepen-Bowers",assigned:39,due:1,completed:20,open:11,overdue:0},
  {n:"Peter Manalac",assigned:21,due:0,completed:10,open:11,overdue:6},
  {n:"Rafael Sencion Sencion",assigned:77,due:2,completed:56,open:16,overdue:0},
  {n:"Saira Julian Guzman",assigned:58,due:1,completed:43,open:14,overdue:0},
  {n:"Sakshi Mahalwal",assigned:1,due:0,completed:0,open:1,overdue:1},
  {n:"Samuel Frias De Paula",assigned:42,due:2,completed:23,open:19,overdue:0},
  {n:"Sarah Swanson",assigned:1374,due:3,completed:871,open:488,overdue:0},
  {n:"Sati Ananda Pimentel Malespin",assigned:89,due:0,completed:52,open:25,overdue:0},
  {n:"Scott Mather",assigned:29,due:3,completed:24,open:4,overdue:0},
  {n:"Stacy Roers",assigned:89,due:0,completed:19,open:66,overdue:28},
  {n:"Steven Saunders",assigned:268,due:5,completed:187,open:80,overdue:22},
  {n:"Sylvia Appla",assigned:540,due:3,completed:182,open:294,overdue:201},
  {n:"Taylor Kidd",assigned:49,due:0,completed:38,open:11,overdue:0},
  {n:"Tracy-Ann Gaudencio",assigned:37,due:2,completed:19,open:16,overdue:5},
  {n:"Tyler Grant",assigned:4,due:0,completed:3,open:1,overdue:0},
  {n:"Victor Abner Moscoso Fernandez",assigned:46,due:0,completed:32,open:14,overdue:4},
  {n:"Warda Gul",assigned:43,due:0,completed:22,open:17,overdue:10},
  {n:"Wilson Mercedes",assigned:137,due:1,completed:90,open:41,overdue:10},
  {n:"Yolanda Ramirez",assigned:75,due:2,completed:51,open:22,overdue:2},
  {n:"Zoltan Rudolf",assigned:53,due:0,completed:26,open:25,overdue:3}
];

const CSV_MC_CHURN= "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1002996767&single=true&output=csv"; // MC churn by coach/rep
const CSV_CHURN_ALERTS = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=724984916&single=true&output=csv"; // daily new churn alerts


const COACHES = [
  {e:"odirlm01@thryv.com",      n:"Mia O\u2019Dirling",   t:"The Dominican Dream Team", col:"#FF5000"},
  {e:"chase.boyd@thryv.com",    n:"Chase Boyd",            t:"Boyd Scouts",          col:"#4A5D8C"},
  {e:"elizabeth.white@thryv.com",n:"Elizabeth White",      t:"White Wave Warriors",       col:"#808080"},
  {e:"kendra.morelli@thryv.com", n:"Kendra Morelli",       t:"Team Thryv-More(lli)",      col:"#29355D"},
  {e:"trisha.stalnaker@thryv.com",n:"Trisha Stalnaker",    t:"Analytics Anonymous",       col:"#E03000"},
  {e:"aaron.taylor@thryv.com",  n:"Aaron Taylor",          t:"Team Aurorians",            col:"#5378FC"},
  {e:"newell.godwin@thryv.com", n:"Newell Godwin",         t:"The Newell Order",          col:"#7C3AED"},
  {e:"ara.dutt@thryv.com",      n:"Ara Dutt",              t:"Team Dutt",                 col:"#0D9488"},
];

const MANAGERS = [
  {id:"carrie", n:"Carrie Reece",  coaches:["odirlm01@thryv.com","chase.boyd@thryv.com","elizabeth.white@thryv.com"]},
  {id:"jake",   n:"Jake Baldwin",  coaches:["kendra.morelli@thryv.com","trisha.stalnaker@thryv.com","aaron.taylor@thryv.com"]},
];

// Coaches who can also switch to another coach's team in their own (locked-down) coach view.
// Coach-role logins with no team of their own: they get another coach's team (never the whole org).
const COACH_VIEW_AS = { "derek zadoo": "ara.dutt@thryv.com" };
const COACH_EXTRA_TEAMS = { "aaron.taylor@thryv.com": ["ara.dutt@thryv.com"] };

const TEAM_COLS = {
  "The Dominican Dream Team":"#FF5000","Boyd Scouts":"#4A5D8C",
  "White Wave Warriors":"#808080","Team Thryv-More(lli)":"#29355D",
  "Analytics Anonymous":"#E03000","Team Aurorians":"#5378FC",
  "The Newell Order":"#7C3AED",
  "Team Dutt":"#0D9488",
};

const TEAM_LOGOS = {
  "Boyd Scouts":"data:image/png;base64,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",
  "Analytics Anonymous":"data:image/png;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/2wBDAQUFBQcGBw4ICA4eFBEUHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh7/wAARCADAAQoDASIAAhEBAxEB/8QAHQABAAMAAwEBAQAAAAAAAAAAAAYHCAMEBQkBAv/EAFQQAAEDAwIDBAUGCQYLBwUAAAECAwQABREGBxIhMQgTQVEUImFxgRUyVJGh0RYXQlJik5WxwTNVcpTS4wkjJDZTc4KSorLiNGR0g7PC8DdDRHXh/8QAHAEBAAIDAQEBAAAAAAAAAAAAAAUGAgMEBwEI/8QAOhEAAQMCAwUECAUEAwEAAAAAAQACAwQRBSExBhJBUWFxobHRExYiUoGRwfAVQlPh8QcUIzIkM3Ky/9oADAMBAAIRAxEAPwDZdKUoiUpSiJSlKIlKUoiUpSiJXDLlRYjfeSpDLCPznFhI+2opulrZjR9m40BLtwfBEdo9B+kfYKy/q3VdynvOT7tPefWcqIKuSR7B4CobEMZjpHiJo3nngrVgmy02JRGokduRjjz7B9VrdWrNMpVwm+2/P+vTXchXm0TTiJc4b58kPJJ/fXzju2ubtIkqTCWGGhySEpyo+0murE1bqlDwLEyapRPIBBOfsrqjkq7AyBo6XPktE2H4aHFsL3u67ot4gr6aUrGNk1LqNy0RUT7lKLobHEnvVDhPsweVdpy73Vzmi+3mOf0JalD6j99Rbto4muLS3Tqp2LYGaRod6YC/Q9+a2GohKSo9AMmo7pDW2nNVd4i0T0rfaJDkdwcLqcePD4j2isqv3DVhBEfVk11JGOFx9aD+8ivAjxL/AG+WmbERIQ+2riS9HcBUD5gg5rW7aK7huMy4/spGn/p3GY3iSoG9+XKw63Bz5aLdlKz/ALZb5PNON2rXTa2gTwouBaKcf6wfxHxq/WHW32UPMrS424kKQpJyFA9CKnaWsiqmb0Z8wqHi2C1eEy+jqG66EZg9h+yv7pSldSikpSlESlKURKUpREpSlESlKURKUpREpSlESlKURKUpREpSlESvxakoQpayEpSMknwFfteFr6aYGkbg+Dg93wD/AGjj9xNYSPDGlx4LbBEZpWxjUkD5rN2619dv+s5T6lHumj3bac/NAqDXO1R7gytqSXFIWMEJOK9F1wvSnXVcytZP21/KlYFeUS1EklQZQcyV+iYKKKKmbT29kC1l4kWwQIaeCPGaSn2J513o0Jls5S2lPuFfsi52KA62b7eRb2nOYDbCnnSn84IHQe0kZ8M1ZsXa5F80rG1HovVEa9RJLfG0Ftd3x+YznkoHkQR1qb/CcSli9M5psefFQMmOYLSTeg3wCOQyHxCgLaEgcq/voK41h+NKdhzGVx5LKih1pYwpB9tcmRioJ7XMduu1VjY5r2hzDcFRTWtxvDEJwW7iQsEHKB6xHsqL27cG7w1BE1tL2OveJKFfWKsK7SoEdlTlwksxmE8lOOAq6+ASOaj7B8cVIdG7YaY3IsD9x0xqmPNcYV3b7DsMtqaVjICgTkA+B51b8KpZXU13wbzOeneqHj9bFBV+xVlj+Wo+IUQ0xruHdn0w18bDq+SUOELQr2c6vDQe6NytJYg3BCZUFICAOim0jkMe7yqhr/tWvTl+bjXVt+E5xcbLjCvVcweqT/CpezySMEnA61x1M7KOcGmu3mCpCjpHYpSEVwbIODh95FbDts2NcYLU2I4HGXU8SVD/AOda7FVjsFdlyrK/b3FZLJ4kg+XQ/wAKs6rjSzieJsnNeT4nRGhqnwH8p7kpSldC4EpSlESlKURKUpREpSlESlKURKUpREpSutOnwYCUqnTY8VKjhJedCMn2Zr4SBmV9a0uNgF2aVxx32JDYcYebdQeikKCgfiKhutNztNaUnLhXFb6nW+EL7tIISpWOEHJ9orXLNHE3eebBb6eknqX+jiaSeSm1Kp+473RG7i1Dj2sIJSHFKedyFJzghOPGrJm6msEG3tzpt3hR2XEhSSt4cwRnkOprVDWwTX3HXsuqqwetpd30sZG9px8F69QzeZRRoKWR+cmpTCuEGbFblRZbLrLqQpC0rGCD41GN3S0/oO4IS42pQAUAFDPI0qzvU77cimFAsr4t4aOHisqNnrXpabtpvWoYNqBP+UvBCsdeEAqV9gNea31Pvr3dvpibfruzy3FBKUSAnJ8OJKkj7VCvN8NY11W0O0uvd8ZkfHQyuj13TZZq3SmXGPuDlLa3ih1LqW3EFSXVA54SPFPLhx5DFbj7MUK6Wnally8Rm4b9wlOTRGaRwIZC8HCU/kjIJA9tehK0fox+8m8PafhrmcZXxqSeHi8+Hpn4V7T1wATwpOABgAV6xU1jZGkNvnbXhbgF+emQuDruUB7RlgabiQtXRkhLyVpjyikfPQrkkn2g8vjVWNOBSQo/Nxk+6ra3puwXt1NiunIcU222PNRWD/A1T8XHdJCzyIwaoGNxs/uGu56r13YueV1C+N2jTl8lAu0ZbLpFi2xMdh9wOx23XO7STgOJ4iQB5qJBP6IFXX2H7RqOHY7jqK/oUyzJjswobamw2VNt5wSABnGep5nNSzR0q0XmwQGrtAiTHoaAz/jWwsoKeXLPnyNTUXJptlLTKUttpGEpSMADyAq8isYYGtaOAHReV1UMpqXuk1ubrn3O09E1Poic2Qn0plJdjLxzQ4kZGPf0+NZxtL5ejoUeRI5++rz1DqRFtskyW87httpSiM9TjkPiaoexJV6OjiHNXM/Gqbj24XNI1Xo2wzpNyVh/1y+aufs9SOG/SWOL57R5f/PdV6VnDZ24MWvVrL8yQiPH4Vd4tw4SBwnqffitBQ7vaprPfRLlDfb/ADkPJIH21M4JIDTBpOYVb2yp3NxEyAZEDNd2lUxr3edyx38xrVHiT44kIjJGT6yj1VxA9Bzr+LXvet25ptsm0NLdCA44426UgJKsAYOefI+Nbzi1K1xaXadFHt2YxJ0YkazIi+ovn2q6qVxxnUvx23kAhLiQoA+2uSpJQJFjZKUpRfEpSlESlKURKUpREpSlESs19oEXFO4DpmKWY6mkGLn5vBjnj45zWlKrHeKboq6qRpu7z/RronBYfS2VBhSugWR+SeWR8aisZgE1KW71s+PHorLsnVmlxAP3C4WINhcgc/hx6KgbddLlbng9AnyYzg6KacKf3VM9Ka9govapurLHEuzjyA25LLQ70J6ZI+arl44B9tRa82ebpq++hXmDlTSwooUSEPIz1Ch4HzFTyHt7ZNYWQ3bRdxWzIR/LW+WrJbV+aFdceROc+Yqp0Tatry2I+038p8j/ACvTcVkw10TX1A9h4tvjQX5kZi/yXb3DRpG1bfMO6TiRJLVyl8Sn3R3q2SkZ4Rxc0nn0qrBcZweL4kuhZ6qBr+rvb7jaZjltuTDsZ5pXrNL8D5+R99XBsto6LeNEvTHpUqO49JWnLZSpKkgAc0LBT1zzxmtoE2I1O40blhpyt8uK53OpsCoPTSO9KHO1OZN9M89AOCp965znm+ByQpQ9wz9ddfv3/wDTOc/0jV/y9krC84p03SeknJOEoA+oJAqgZbYZlOtJPEELKQfPBrlraKopLGU66ZrvwjF6HEt4Uwzba+Vtf4XFgeVelpi0vXzUMG1xyUrkPJRxhOeAZ5qx7Bz+FX1obbTR7+mrVcZVrMiQ/FbdcLjqiCpSQTyzjxqd2iw2W0ZNstcSISMFTTQST7z1qVpdnZSWvkcLa5fYVcxHbunY18UEZLsxc2Avp1uoTvNdm9M6FRDjFPpssCM26QOPhA9ZWfPH76zwbjcD1nSf1pqw+0XdTM1o3b0Ky3BYCSPDjV6x+zFR+4aaRF2xt2olJPfy5riM8+TYGEj60qPxrRisklRVPbGcmDw17yuvZunp6HD4XTC7pj43t3BT61yrlcthVrhNol3COpSFqKAtxLQUckeOQPHriqbTKlNjAdWke2rk7MstbirvBWQW0JQtIPtKs/wqdXbbmzTULajyJMNhaiosICFtgnrwhaTw+4ECus0EmI00UrHZgWt2KMbjNPgdfUUssYIc7eB6EXtodOCzF6bK54eUkk5JT6pP1V++nzfpkj9YauLWO0Nks+m7hdmbnNU5GZLiUrCeEnyOBVRWCK1NvsCG9xd0/JbbXg4OFKAP76hqmkqaV7WSHM6Zq14fiNBiEL5oG3Ddcul11pEh+Q33ch5x1Gc8K1Ej7a40KKDlBKceValt22GiYRC02VDyvN5xS/sJxVL77swYmt/QLdEYisx4zaeBlsIGT63Qe+umtwialh9LK8HpmuDCNpqXEan+2p4yMibmw06C64NmZEwa8hMNo7+O+S3JbWjjQUYzk58iM1pMWe0A5FrhD/yE/dVF9nIJN9lEgZ4mwD/sOn+FaCqw4BHakBOdyVR9tqgnEy1otYAdvH62VD713iLYb3JstrsNpZEuMDIfMZJcUVAgYPhiqcS2lLgcGQsY9bxOOlWZ2i/8/wAH/urf8aiOltOvaiTMYgPJNwYb71mKRzfSPncJ6cQ5cvGq5iRlmrHRtzsTYK+4AKelwqOd+VwCTr0ufvIdF+WHVWobG8HLZdZLIH5HHxIPvSeRq4dB7yxJy24OpmkQ3jyTKb/klH9Ifk+/p7qp3Ta7PFvBj6lgPuRVHu3S2oodYOfnAeOPEEVMtVbUymbYL1pWaL1bVo7wJSP8aE+YxyV8MH2Vsw+atjaXwneA1br3eS58bpMJqJBDVt3HO/1fawJ/9DL4OXvbu7jagtGsBAssttmJHbbcylKVh7iAVkny545VcVgnfKdkg3HhCfSY6HcDw4kg1jdZcWsBxSioer63UY5YrYumo/ounrdGxjuoraMe5IqZwWtlqppXOOWVhyVT2twqnw2kpo4wN7MEgWvpmV6FKUqxKiJSlKIlKUoiUpSiJWXd7mVsbl3Pjz65QtJ9hQK1FWfe0pbyxqqFcQPUkxuEn9JJx+4ioPaCMupLjgR5K47DTCPE90/maR4H6Kx4lltmv9tbWbogKfXETwSUj123AMEj2ZHSqSdRqTbHWPqktuoOUqGe6kt5+0H6watfs5XhEzSL1pUpPfQXjhPjwL5g/XxVMNe6Ut+rbIuBLAQ8nKo74HrNK+7zFa5KQV1OyoiNpABn9FvgxQ4NXzUNSN6AuIIPAHQj4aj6qtdypdo15twnU9tZAuFvUkSED57STyUk+ac4IP8A/akfZ1fbd2/LST6zMtxKx7Tg/uNU3bJV32+1i7FmsghB7qZHV6zcho9evIgjmDWmdMwLPAtTZscRiNEkAPgNJwFcQHP6sVhhjjU1Jndk8Czh15rbtExtBh4o2XdG928x19Bxb33Hau9LVwRHl/moUfsrGEo5kuq81k/bWyL6rgsk9Y/JjOH/AITWNXDlaj7TXPtOf+sdv0Xd/TxuU7v/AD9VrzQn+ZVkx9AZ/wCQVDN2tzXNLTRZ7VGbenlAW44781sHoMeJxzqZaBOdD2M/9wZ/5BUF3t0FEubErVTU70WRHYy8lSeJLoSOWPI9BUxWGcUd6f8A2sPlxVWwltE7FS2tF2EnnrfK9s7Kib3c5l4usi5znA5JkLK1kDAz7BXvXvW8y6aOg6XVAiNRYfAUOJ4uMlIIz1xzyfCo7bIpnXGPDSsI71wJKj+SCeZ+A51aMfZSU9YU3EXtAdVG75LPo3jw5Cc8VU2kirJw8w5310+q9WxKqwuiMTaohu7m3I5Wy4KFbf6xn6OujkyGwy+l5AQ625nmnOeRHQ1qWwXJm8WWJdI6VJalNJcSlXUZHQ1kC1x2XrvFiy1qbZW+lt1SeqUlWCR8K2HaIMa2WuNb4aeGPHaS22CcnAHn41O7NvlLXtJ9kcOqpm30NMx8UjW/5HXueYCju8K+722vRz1ZSPrWms0aP/zstH/jWf8AnFaM3xWUba3ID8otj/jFZy0j/nXaf/Gs/wDOK0Y8f+ZGOg8V3bFMthU7uZP/AMhbEHSsx79NqRuXPUoYC22lJ93AB/CtODpVAdpa3KZ1LAuQHqSY/AT+kk/cRUptAwuoyRwIP0Vb2HmEeKBp/M0j6/RedsHMTG1SlpRwHXkfH1HE4+tQrSFY403c3bRfIdwbJHcvIWoDxAUDj7K2HGebkRm32lBTbiAtJHiCMitOzs4fTmPi0+K69vKMxVjZ+Dx3j+Vm/tCuhe4jyB/9uO0D8U5/jUc22uBtmu7PLBwBKShR/RV6p+wmvV3vkok7lXNSCCG+Bs+9KADULbWW3ErScKScg1W6ybcrnSDg7wKv2F0wkwaOF35mAfMLSG7O3EbUsZy6Wppti8IGTjkJAHgr9LyP11Vu2Wubhom7qtdzQ8bapwpkMKB4mFZwVJH7x41oPSN2avmmoF0ZUFCQylSsHOFdFD4HIqC707eovsRy+2loJujKcutpH/aEj/3Dw8+nlVnrqJ1xWUmTte0ffzXnmDYsyxwrExeMmwJ1adNeXh2Kv99rVb2b7Cv1oS2YN1Z73vGvmLWDzI94wa0HZHkSLNCfbOUOR0KSfYUis+7MXaLKuSdHagjNzbdJWVx23057l4A9PLPMe/41othpthlDLKEtttpCUJSMBIHQCssH3ZXSVLMg61xyI181htUZKdkNBLcmO9ne806fEWsexf3SlKnFTUpSlESlKURKUry5d+t0fiCHHJS0/OTGbLnD7yOSfiRRF6lVX2lIQe0lCnBOVR5XDnHQKSfuFdvUW7ljtC1plTbNACM8XplySp0f+UyHD8CRVU7o9oXRtz0zOsrCJN3fdQO6WxG7hpCwcg5WoqP1CuWtgM9O+MakKSwesFHXRTu0aRfs49y8HRepbjpW9t3O3qBIHC60r5rqPFJ++rqj74aaUylT9vuTbmOaUpQoA+/iFZn2k1Xa9Tati6Yvtvcjm5vJZizI7vNhZzgKSeSgTgeBFdXfaRL0VrZemrXcw/6KlK3X0tAcRPPhwc4xVeoqTFKQBjLWPPOyvOLYps7iRMs29vNyyBBI8MutirO3Z1ZB1dqBqfBhuR22mA0S5jiWck5OPfitAbUokI28sqZOe89GBGevDk8P2YrPvZdh6Z3AMh28SVKulvUFLt/DwocR4OZ/KGeRAxg+w1Zvac3Hum22jIblgit+mz3iw08tHEiOEgEnh6E+A+Nd+GUVRHM+oqLXdyUJtDi9DPSQ0VEDuszufDPtz7lZ9/TxWK4JHPMVwf8ACaxspJLhSASrOAKurs9buS9cWG3Qr+yh65SHpMd6Q2kIQS2lC0gp81IWen5hrli7MPs6zTM+UGDaEPd8lOD3vXITjp8c1rxyglqjH6MXtkfjZdGx+NUuGtnFQ61wCOtr5d6snbw8WhbH7ILI/wCAVHd/pxibePtJVhUp5DXXwzxH/lr1L9qjSO3Om2Gr1eI8NmKwENNLWC84EjA4UdSazlvX2hNL6ptDVusdruS1sv8AeB2RwtpUMEdASak6mKQ0jo2ZutZV6gqIG4myeU2ZvX77r+9vIHp+og3k+q2rp+kQ3/761o2hKG0oAwlIAArDG129du0rfHp1z00ue240G0pbfAKDxBWeYweaRWtNo9ybDuXZH7lZG5TJjOBqQzIRhSFEZHMciCPGuTBqJ9LCRILEqS2sxeLEqoGE3a0a6LPe5tvRp7Wl1jOqSyy2+XEKWeEBCvWT9hrUGiLsxfNJWu6R32n0SIyFFbagocXCMjI9uayB21tRQ7luU3ZoPW3R0olqB5LdPMAj9EECoh2ftwtSaS11ZbdBubwtM24NsyoSlZaWHFBBVg9FDIOR5VsoMO/tJJHg5OOn32rTjWPficEMRbYsGZ5mwB8Fs/fNJVttcCB81TZP+8KzhphXBqO2ueCJbSj8FitbaktUe/WCXaZCiGpTRQVDnwnqD8Dg1V2iNn37Vdn5d5nx3WEYDIaBycKCsqz05Jx49a4MVw6aoqo3sGXHpY3U1s1jtJQ4bNDMbOuSBzuAFcQ6Co1uJpGLrGyJgPvKjutL7xl1IzwqxjBHkaim4W+u32jH/RJFyVc5gzli38LpQR4KVnAPxqsrj2urYh0pt+jZbqPBT0xKCfgEmrBJG2VhY8XBVIp6iSmlbLEbOGYKiF7tsuz3WRbJzZbkR1lCwf3j2GpVaN0NWWuxItEWW13TaOBpxbQK20+AB++vCv8AvtoLXDjf4SaZuNmlpHAmfEdS9wj9JOElSR9flUse2slcbS42oLdIjvIS4ju23FvFChkHu0pJHKqdLhVbRyk01yDyPDqvVabaXCMTp2ivADhwIuL8x5eKg8Vi4Xy8IYaDkqdLdwPFS1E9TUi3T0uzpS8wrezlXFCbW4ok+s5zCj9YNTrTsjSe26VPPPwPlBQwuVdJzUcgeIQ2jjWB7xk1We/O7elL61CettyZn3COooUIkVYbLZ5/yiyM4PknxraMBkFK4uzkNvh+5XKds4HYkxrMoGggnmbZG3IcFIdrNxpWkFLhS2ly7W4eItg+s0rzTnz8RVkq3u0v3ZKIN0UvHJJbQB9fFWQp25Md1UNMSxCMhtsJklUgrU6rPNQ5AJ91Ru/asu1ydKUOqhspJAbZUQT7z4muqjp8UhAiuN3mc7KOxau2cq3GpLXF5Ogyv1PDPmr9tEhy57jxZkCOWFSLklxtpPPgyvOPgK1qOlfOPbHcy/aF1KxeGA3ckNgpVHl5UCk9eE9UqxkZHnW69qdxtO7jWEXKyP8AC+3gSobhHex1HwI8R5EcjUjhlA+kD991y43UFtDjUWKOi9EwtDBbPVTGlKVKKuJSlKIlKUoiz32ot6J2ibqxpiww47s5bAekPSUlaG0q+aAjOCeWeeRWWdT6/wBa6pc4LvqC4SkqOEx0LKWx7AhOB9lXr287NHZuunb62wEvSG3I7rg/K4MFOfdxGoLsBufpLbmx3Z+66aF0vjjwVCdDSMpRw4KS4clIyM4Aoi8PRmyO5erOB+Lp56HGc5+k3BXcJ9+FesfgmrQt/Zq07YWUy9w9woUFAAKmY6kt/DjcOT8E1B9f9oncPU5cjw5qLFCXkBmD6qyPa4fW+rFVZcF3SVOInmY9LWQSHuJTis9OR50RbT2rs/Z5tl/iRNKy7ROvYWDHckPKdeKx4oK+QV/RrN/akjrY3ovKl9HVBafdzH8K8HSW3+49wucSRYNL3pMhDiXWJHo6mkIUDlKuNQCRg8+te32k03JvcUMXp1t65twm0y3GxhC3MniIHvoiiW3mrLnonV8DUdqcIeirytviwl5s/ObV7CP4HwrXvaSctuvuzh+FFpUH2G+5nsqHVIzwqSfIjiII9lUntptszrns632fBioVfrVdXHoziU+u62GWyprPiDzIHn767PZs1aqZpnU21N0dPcXOBIdtgWfmPhBKmxn87HEB5pPnRF4/ZevKrfq6OwpR4WrjFkJSPJZVHX/6yc/0avHtIb9I0c49pbSimn77jhkSSOJEPPgB0K/sFZC09eZ2nZ8l+GrgfWypjiBwUHiSoKB8wpKT8K9fbbSt23I3BiWVt51x6Y6XZkpZKihsHLjhJ6ny8yRRF6eidF683g1M8/HW/OWV5mXKY4S21nzUep8kp+wVfls7Pu0+j4Qka+1QmY+E+ul6WmK1n9FKTxn6zVZ7664n6Xvn4t9CPTtP2Wxo9GdbYX3a5b3VTqiOZzkePPrUEsm3O5OrnS/C0zeZvH63fyEFCVZ/TcIB+uiK9r5feyxZEKZjafbu60cv8ladXk/0lqAqxtj9ytuLnpe7RdHWhdkYsrCpT0RxoJyjBJWCCeLmCDk56VjLcHRd60NeGrRf/RET1speWyy+HC0D0CyOQPjjnXc0PrVWlNMamtsSD3k2+xkwzKU5gMM5yoBOOZV7/CiLzZjs7Wuv1rUsrm3q5BIUefrOuYH769DW9mVt/ulLtjTi3haLglTSlHmtKVBSc+3FcW09+tumNwbVqC6okLjQXC7wsISpZVwkJ5K5dSK5949UwtZ7g3DUcBqQ0zL4DwvhIXkJAPzeXhRFvnS2p4J2uturbpJRFhqtrct9xw8kAoBP78VkLfTfy/a1lv2rT779p0+klAS2opdlDzcI6A/mj45qK6v3Uvd+22sOhkFUe321hKHwD/LqTyTkj8kDHI+NTLs96LhW7St23f1NbFz7fZUFVuh8OQ+8k4LhB6pSSMe3J8KIv3aXs4aj1VEbvWp5J09anAFoC0ZkOpPPPCeSB7Vc/ZVnP6B7Neh2gi+3KJPktp9b0icp5xR/oNHA+qs333WW4Ovbo629c71dFPLKkxI5WpKRnoEI5YHur1rRsfuZcoip72nl22GhsuuSLi8lhKEgZJIUeIcvZRFOtfa72It0QK0Pt/FuF0bWC07MZWmMn2qSVZX7iMVWWqd1td6hQpiVfXosM8hEhAR2Ujy4UYz8ahTg4FqTxJVgkZSeR91WJsFq/S2i9XybxqqypurCYihFT3CXFIe4k4I4uQ5ZGfCiLoaO2v3C1qpL1n09OfYWR/lUj/FNYPjxrxxD3Zq2bJ2XXIUdM3XmtbZZ2BkrbYIJx/rF8IH1GvI192ndZ3kLi6ajx9PQsYSWwHH8f0jyHwAqmr5cr9dHUzr1MuEtb+Sl2StauPzwT1+FEWr9H6Y7Mmn5rMZV6tV3ncQQHLhJLqVKz5YDf2VS/aj0VF0luG7JtqeCBdFLfbQkAJbVxc0px4YKSPfUFsuiNY3rg+StL3mYlZwlbcNZR/vYx9tXVvNpLVMXYuyO6vV3l6tobcXk8S22VEthClDqUhLWTz5nrRFTOlND6l1VabnctP29VwRa+AymWTl4JVnCgjqoeqemT7K4dEaqv+htTM3qxylxJsdXCtCh6ric+s2tPiD4j9xq4ew3eDC3Qn2lSgG7jblEAnqttQI+wqq7N+9iLNr2O9eLIhm2akSnIcSnhalEfkuAePhxdfPNEUr2V3Psu5mmxOhcMa5RwEzoKlZUyo+I80HwPw61Pa+bFgu2rNrNe+ksIftl3t7hbfjujAWnPrIWPykn7iPA1vnaXXtp3E0exfrYQhz+TlxirKo7oHNJ9niD4iiKXUpSiJSlKIs79u2GHdvbNNxzj3Eo/wB9B/s1mbZ7Q9y15rONa4VvVMjMlL05IfS1wsg8/WPTPTkCefStd9smIJOyUtzg4jHmMu58uZH8ayJtLuHdtt77LvFnjx35EiIqNwvglCcqSQrAIyRj7aItlaa2a0pY4/fuw4FsbQn10xBhQH6clzLh96SgeyvKvm6Oye3RebtiYMyeTlabayHXFq/SdPI+8qNZG1xuTrXWbylX+/y32iciOhXAyn3ITgVEaItI6s7WOoZLhRpmwQrcyDyXKUXnCPcMAfbVKbk6yn661F8u3SNHYlqaCHO4BCVEE88Hp1qPQ40mY+liHHekPK5JbaQVqPwHOuzeLPdrO6hq72yZb3HE8aESWFNqUnzAUByoi2D2Ef8A6YXf/wDcL/8ASaqpO0zoybtpujH1Zp4KjQp7xlRloHqsvg5W37jnOPIkVc/Ystjtq29mtOucfpT7c1PLGEuNJwPsqx949ERNwNBT7A+EpkKT3kN0j+SeT80+49D7CaIvnA+4p59x5QAUtRUcDAyTmtV9gmzR/RdS6gUkKkd41DQSOaUgFase8lP1Vlu6QJVsuki2zmlMSYzqmXkK6oUDgg1bmye5V12Uvlwtt9skh+BPSlxTOeBYUMhLrZIwpJGR7cDnRFt12x2V26fKjlpgrn8IT6SqOku4HhxYzUX3k3Hs222lnLlOWhyc6kogwwfWec8OXgkeJqkNU9rRLsVUfSulnEy1+q27NdCgCfJCep+NVU1pXX25mqRddVquLsmTgoY7vMlxH5rbRwGkfpr4UjPj0oi8G0Wu+blaqn3+7OyVoefzJkIRxLceX/JsNJPJSycADoACTgCuDdDbXU+3UyLH1E1GSJaCthbDwWFAYyPAgjOOYraW0G10bSsaJNubMb02M2Uw4jJKmYIV84gnm46r8pw8z0AA65x7bV4M/dtu2heUW2C23jyUvKz+8URVpt3t/qPXcxUawMx1KS4Gyp93gTxFKldfcg594869HdDafV23USFL1E3D7iYtSG1Rn+8AUkA4PIY5H99Xj2LtNw3oPynLhsvcTbzqS4gK+csNjr/ql/XU/wC1jo+Fc9nLhKhW+O3JtjiJaVNNBKuEHhUOQ6YOfhRFhOvpXtnYYdl20sdiS024w1b20OAoHC4SkFRI9pJPxr5v2i2T7vLMS2xXJUgNqcDTYytSUjKsDqSACcDngGtMbddqWHaNHwrVqOwzJc+Eylj0hh1IDwSMJKgehwBnrRFqO1Wi02lnubXbIcFv82OylsfYKzL2ut4Y64r+gNMzAtSjw3WS0rkB/oUkdf0vq86jWuO0BrvcJLli0TZZFsjujhdMYl2QUnlzXgBCfM8vfXDs1stebjdGbk80w88lXEZTo7yJEPioHpIdHgE+okjJUSMURQi07cXEaBvV2kW4uXFmKiUpDhKRBjkghSvN1f5KPBIJOMioPpexXPUt/iWKzRvSZ8tfA03xBOTjJ5k4GACfhX0C1TpC32fZvUdktyVuKdt0hx5908Tsh3gJLi1eKiR8OQGABWCNAalk6P1jbdSxGG334DpcQ04SEqPCU4OOfjRFszQ+xGnrVEYcftUGA8hKStwf5XJUoDmouuApRnyQgY867eoNUbKbdPqemSLc/dEDhPAPS5Z9nEclPuJFZP1/vPuDrNTjdwvbsSGv/wDEhHumseRxzV8SarxRKlEkkk9ST1oi1FrDtZPnjY0hplplPRMicviPv4E8h9ZrxbRu7cd1ozmi9TQIwuM6LJYiyI6eFCiW+8SlSSTz42k4I86zu2lbiw22hS1qOAlIyT8K78R67advcaY0JNuuMN1D7JWgoWhQOUnBoimXZ6uRsW9+mn3lFsGb6M5zx/KAt4PxUK+iNfL2Jd5TOpGb6shcpuWmWSAEgrCwroOnMVf2o+2NfGHiLPoBksjGFSJRWT5/NxRFb/ad2kj6904u82qOlOo7e0SypIwZLY5lpXmevCfPl41l7s87gytuNxGVy1rbtUxYi3NpXLhGcBePAoJz7uIVZ2i+2jAkXBuNq3R8mCysgKkQllzg9pQrmR7jVbdpdOjpeu0ah0XdYsyFeY4lvNs8u5dPzsjHqk9cdQSaIt/trS42lxCgpKgCkjoRX9VCdiJkufs9paVOUpUhduaClK6qAGAfiADU2oiUpSiKF74aZn6w2sven7X3ZmyWUlhLhwFKSsK4c+GcYz7awPp3QOq79OlRIFrVxQ3SzKW6tKEMrBwUkk8yPIZPsr6WV12oMJqQuQ1DjtvLOVuJbAUo+0+NEWJtHdmXXd8fC7g/Es8H/TvBSnFjHVLfI4/pcJ9lXnorsy7d2Pgeurcu/wAlJyTKc4Ws+xtOAR7yau6lEXmWPT1isUdMezWeBb2k9Ex2Etj7BWbu2xozUd7vthu9isM+5NIjLYeVEYU6Uq4sgFKckcvHGK1JXRvk826AXkNB59ag2y2VYC1q5AE+A8SfAA18JAFysmtLiAFX3Zx0tqLTOhmGtTMNRpi2Wm0sIXxKbbQnA4z0CuZyBnGOtWfVE33dVLFxcZbeuU4oUUqdZfTHaJH5iQknh8iok10PxtK+jXf9p/8ARUW7GaRpsXKxs2SxR7Q4R5Hs+pBVc9o7ZvWtx3dm3HTVgkXGFdil5DrPCEtuEALCySOHnzyeoNaat+g7JO0XaLNqyz267PQ4yEKL7KXOFePW4SRkeNVX+NpX0a7/ALT/ALun42lfRrx+0/7uvn43R+/4+Sy9T8V/T7x5qx7Hs/oGyOqXa7KI3EcngdUD/vA8WPjUxtNptlpZLNtgx4qFHKu7QAVHzJ6k+01Q/wCNpX0a7/tP+7p+NpX0W7/tP+7p+N0fv+Pknqfiv6fePNaFrD3ah0HrN3eK5XGPYblcYlxUhcV6LGU6kjhA4Dwg4IxjBq3PxtK+jXf9p/8ART8bSvo13/af93T8bo/f8fJPU/Ff0+8easLYPRStG7fWmPOYLN1VCQiWjiyEHiWvh5csguHJHWpxebfGu1omWuYgLjy2VsupI6pUCD++qF/G0r6Nd/2n/d0/G0r6Ld/2n/0U/G6P3/HyT1PxX9PvHmqj200HqXRXaftFmVAkrTEmrUmSGVd25GKFAuA9McJx7+Vaq1PtNt5qOQqVc9K24ylL41PtNBtaj5kpxxfHNVtE3YZVJQJTN8baJwpbdwClAewFAz9dW/bbazcbexOiX+8OR32w42r0gc0kZHhXVTV0NTf0RvZR1fg1Vh9jUt3b6cfBda07e6RtjCGGLQ0tlHzWnCVNj28Hzc+3FSltCG0BDaUoSkYCUjAArx/kFX8+Xj+sD7qfIKv57vH9YH3V1XPJRu633l37xFM60zIIUlJkMLaBUMgcSSMkfGvnJdNutXxdcTtJG0LcukVRUtCFpCOA8wvjJCQkjmCSK+hnyCr+fLx/WB91ddelIy5QlLuVyU+kYDqnElQHv4c0ueSbrfeWLtMdnXcK+ykJQ1CiReXeS3nFBseYTyys+0Dh9tXdonsraOtqUPamuM2+Pges2g+js59yTxH/AHquv5BV/Pl4/rA+6nyCv+fLx/WB91Lnkm633lw6Z0XpLTTQbsWnbbbx4qZjpCj71YyfiaiPaQb0TB2wu+odXWKFckwo59H7xGHO9VyQErHrDmR0PhU1t78+FdE2u4PeltutlcaUUhKjw44kLA5ZGQQRjIzy5c6E/wAIdJfa2XhMNqUGnro33gHjhKsUa66+PZuFZJ0RAma1vsSyadjKlXGWrCI6eqR1JJPRI8Sate+dm3dW2gKYtUK5pPX0SYnI+C+E/VXc/wAG1Cgu631VOdQgzI8BlDBPUIWtXHj4pRW5qyWC+dcnZbdGMw9Ie0ZcQ2yguLI4DgAZOMK5/CoVoGfp+duLYbPeWJkiBLuLUaSlj1F4UoJwM8+pGfHGcc6+pNVdcdK7LbZXebrm422w2WfIcU+uXIOVhZHMtJUTwk+IQB40RWVb4kaBBYhQ2UMRmG0ttNoGEoSBgAD3Vz1kXc/toWyE+uHoGxG4lKsGZPyhs/0UDmfeT8KtLsv76Rt4LZPjzIDVtvlu4VPsNrKkONq6OIzzxkEEc8cvOiK6KUpREpSlESlKURK8nVUN6VbkOR2u+ejOh5LWcd4MFKkg+ZSpWPbivWpXxwuLLJjyxwcFl286Ani5P/Js2A+wVFSQ9ISw8gHwWhZBSa6f4A37862ftFn+1WqH4kV9QU/GZdI6FaAf31xfJtu+gRf1SfuqAfs7TucTcq7x7dVrGBu6Dbp/Cy5+AN+/Otn7RZ/tU/AG/fnWz9os/wBqtR/Jlu+gRf1Sfup8mW76BF/VJ+6sfVyn5n7+Cz9faz3R8v3WXPwBv351s/aLP9qn4A37862ftFn+1Wo/ky3fQIv6pP3U+TLd9Ai/qk/dT1cp+Z+/gnr7We6Pl+6y5+AN+/Otn7RZ/tU/AG/fnWz9os/2q1H8mW76BF/VJ+6nyZbvoEX9Un7qerlPzP38E9faz3W/L91lz8Ab9+dbP2iz/ar9/AG//nWz9os/2q1H8m276BF/VJ+6vz5Mt30CL+qT91PVyn5n7+CevtZ7rfl+6zFE27vb0hDbkq0R0E83F3BohI8+RJrQ+mHrFY9PwrS3e4DgishvjMhA4j4nr516/wAm276BF/VJ+6nybbvoEX9Un7q76LDI6Ikx6nmoXF9oZsWa1s+QbwH2Vw/Lll/ne3/1lH30+XLL/O9v/rKPvrm+Tbd9Ai/qk/dT5Nt/0GL+qT91SHt9FB/4evcuH5bsv872/wDrKPvp8t2X+d7f/WUffXN8m2/6DG/VJ+6nybb/AKDG/VJ+6nt9E/w9e5cPy3Zf53t/9ZR99FX2yJSVKvFvAHMkyUffXN8m2/6DG/VJ+6gt1vBBEGMCOhDSfup7fRLw8j3LzI0n5ZvkeTDBVb4aFn0gjCXnFAABHmkDOT0JIx0NQ/tPaHXr/Zu82aMjjnMoEuIMcy43k4+IyPfirNAAGAMColuxuDp7bXSTuo9ROuBhKw2000nLjzh6JSP419aLarB7w61hYBfOrsv6+c213lttwmKLVvlL+T7klXIJbWoDiPPlwqCVZ8ga+he4u6+gdAQ+/wBS6hisOFPEiM2rvH1+Iwgc/rwK+Ye519tepde3i/2a1G1Qp0lTzUUr4u7yc9aj8qTIlOl2S+484RjicUVH6zWSwWrd1+2TfbkXYGgLWi0xjkCbKAcfI8wn5qftrMmqNS3/AFPcl3LUF2l3KUs5LkhwrPwz0qVbJ7R6r3Zvj1v082wzHihKpc2SohpkE8hyBKlHBwB5c8VLN8uzbrLa6zC/Oy4l6s4KUvSYqVJUwo9ONB6J9oJ9uKIqSqwOz7r57bbdW0alC1CEHPR7ggflxlkBfhzxyUPakVX5pRF9lIr7UqM1JjuJcZdQFoWk5CkkZBFclZ37CO4n4W7V/g1Of47ppwpj+sfWXGOe6V8ACj/ZrRFESlKURKUpREpSlESlKURKUpREpSlESlKURKUpREpSlESlKURKUpREpSlESqK7bmh5OsdmZEuAFLmWRz01LY/LbAwsfVz+Bq9a/h9pt9hxh5CXG3ElC0qGQoEYINEXxqpVndprb1zbjdi52httSbdIWZUBR6KaWcgfA5HwqsaItWdgndTS2jzfNLannMWsT3kSost44bUoJ4VIUr8nkARn21pntTOzH+z1qhyzxkT++hpJ4TxDuipJKxjrgc6+XVXvZ+01rC37MK26VBhyiIqoTdweJLiY5BATjoSEnhBPh7aIqJPWvyv09ale3O3Os9wbkmDpSwyp/rBLj4TwsM9Oa3D6oxnOM58gaIr4/wAHHHuK91L9JZUoQG7RwSE55FxTqe7+xLn11vSqs7Nm0EHaPRarf3yJl4nKD1xlJTgKUBgIT48CeePaSfGrToiUpSiJSlKIlKUoiUpSiJSlKIlKUoiUpSiJSlKIlKUoiUpSiJSlKIlKUoiUpSiKgO21tc/r3bpN5s0RUi92MqdbbbTlbzJ+egDxI6ge/wA6+dC0qQsoUkpUk4IIwQa+y1VZuD2fdqtbz13G76ZbYnuKKnJMJxUdbhPirhOFH2kURfLqrG2v2U3G3FW25p6wPJgLPO4S/wDExwPMKPNX+yDW8NFdmnaHStwRcI2m/lCU3goXcXlSEpIOchCvVz7cVcDLTbLSWmm0ttpGEpSMADyAoizLtL2PtG6f7qfraWvUs9OFejgFqIg/0QeJfxOD5VpCz2u22a3M260wIsCGykIaYjtBtCAOgCRyFdylESlKURf/2Q==",
  "The Dominican Dream Team":"data:image/png;base64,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",
  "White Wave Warriors":"data:image/png;base64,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",
  "Team Aurorians":"data:image/png;base64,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",
  "Team Thryv-More(lli)":"data:image/jpeg;base64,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"
};

// ── ORG CHART (source of truth for coach assignments) ──────────────────────
// Updated from: https://docs.google.com/spreadsheets/d/e/...?gid=352807280
// Key changes vs previous: Dorka Frias Lantigua → Kendra Morelli,
//   Steven Saunders → Kendra Morelli, Sidharta Goris removed from roster

const NAME_NORM = {
  // Aaron Taylor — ANZ
  "dave crisler":"Dave Crisler",
  "ellise payne":"Ellise Payne",
  "indu vijay":"Indu Vijay",
  "matt daly":"Matt Daly",
  "nikita siepen-bowers":"Nikita Siepen-Bowers","nikita siepin-bowers":"Nikita Siepen-Bowers",
  "peter manalac":"Peter Manalac",
  "sakshi mahalwal":"Sakshi Mahalwal",
  "sylvia appla":"Sylvia Appla",
  "tracy-ann gaudencio":"Tracy-Ann Gaudencio","tracyann gaudencio":"Tracy-Ann Gaudencio","tracy ann gaudencio":"Tracy-Ann Gaudencio",
  "warda gul":"Warda Gul",
  "zoltan rudolf":"Zoltan Rudolf",
  // Chase Boyd — US/DR
  "alejandro rodriguez-medina":"Alejandro Rodriguez-Medina","alejandro rodriguez":"Alejandro Rodriguez-Medina",
  "chelsea dingus":"Chelsea Dingus",
  "eric johnson":"Eric Johnson","robert johnson":"Eric Johnson",
  "florence francois nova":"Florence Francois Nova","florence francois":"Florence Francois Nova","florence nova":"Florence Francois Nova",
  "joseph guillermo carmona garcia":"Joseph Guillermo Carmona Garcia","joseph carmona":"Joseph Guillermo Carmona Garcia","joseph carmona garcia":"Joseph Guillermo Carmona Garcia","carmona garcia, joseph":"Joseph Guillermo Carmona Garcia",
  "misty decatur":"Misty Decatur",
  "sarah swanson":"Sarah Swanson",
  "scott mather":"Scott Mather",
  // Elizabeth White — US/DR
  "anthony yen":"Anthony Yen",
  "damita hill":"Damita Hill",
  "deivis pena":"Deivis Pena","deivis":"Deivis Pena",
  "elianny tena antigua":"Elianny Tena Antigua","elianny":"Elianny Tena Antigua","elianny tena":"Elianny Tena Antigua",
  "johnny cornielle":"Johnny Cornielle","johnny":"Johnny Cornielle","johnny cornielle montas":"Johnny Cornielle",
  "juan liberato":"Juan Liberato","juan liberato paula":"Juan Liberato",
  "kennedy sanchez":"Kennedy Sanchez",
  "luis aguasvivas peralta":"Luis Aguasvivas Peralta","luis aguasivivas":"Luis Aguasvivas Peralta","luis peralta":"Luis Aguasvivas Peralta",
  "michael furlong":"Michael Furlong",
  "wilson mercedes":"Wilson Mercedes","wilson":"Wilson Mercedes",
  "yolanda ramirez":"Yolanda Ramirez","yolanda ramirez-drake":"Yolanda Ramirez","yolanda ramirez drake":"Yolanda Ramirez",
  // Kendra Morelli — US
  "ashley shaffer":"Ashley Shaffer",
  "karissa hernandez":"Karissa Hernandez",
  "karmita turner":"Karmita Turner",
  "katelyn ankrom":"Katelyn Ankrom","katelyn anderson":"Katelyn Ankrom","anderson, katelyn":"Katelyn Ankrom",
  "libby booher":"Libby Booher",
  "mj brielmann":"MJ Brielmann","merve brielmann":"MJ Brielmann","merve (mj) brielmann":"MJ Brielmann",
  "mark velazquez":"Mark Velazquez","william velazquez":"Mark Velazquez",
  "misti dixon":"Misti Dixon",
  "stacy roers":"Stacy Roers",
  "steven saunders":"Steven Saunders","steve saunders":"Steven Saunders",
  // Mia O'Dirling — DR
  "darling danais santos taveras":"Darling Danais Santos Taveras","darling":"Darling Danais Santos Taveras","darling santos":"Darling Danais Santos Taveras","darling santos taveras":"Darling Danais Santos Taveras",
  "heidi torres uribe":"Heidi Torres Uribe","heidi":"Heidi Torres Uribe","heidi torres":"Heidi Torres Uribe",
  "irina larianni molina molina":"Irina Larianni Molina Molina","irini":"Irina Larianni Molina Molina","irina molina":"Irina Larianni Molina Molina","irina molina molina":"Irina Larianni Molina Molina","molina molina, irina":"Irina Larianni Molina Molina",
  "ironelis cabrera bautista":"Ironelis Cabrera Bautista","ironelis":"Ironelis Cabrera Bautista","ironelis cabrera":"Ironelis Cabrera Bautista","ironelis bautista":"Ironelis Cabrera Bautista",
  "jathzelyn elizabeth fortuna paulino":"Jathzelyn Elizabeth Fortuna Paulino","jathzelyn":"Jathzelyn Elizabeth Fortuna Paulino","jazz":"Jathzelyn Elizabeth Fortuna Paulino","jathzelyn fortuna":"Jathzelyn Elizabeth Fortuna Paulino","jazz fortuna":"Jathzelyn Elizabeth Fortuna Paulino","jazz fortuna paulino":"Jathzelyn Elizabeth Fortuna Paulino","jathzelyn fortuna paulino":"Jathzelyn Elizabeth Fortuna Paulino",
  "juan sanchez":"Juan Sanchez","juan sanchez sanchez":"Juan Sanchez","juan":"Juan Sanchez",
  "lisbeth gruning soriano":"Lisbeth Gruning Soriano","lisbeth":"Lisbeth Gruning Soriano","lisbeth gruning":"Lisbeth Gruning Soriano",
  "samuel frias de paula":"Samuel Frias De Paula","sam":"Samuel Frias De Paula","samuel":"Samuel Frias De Paula","sam frias":"Samuel Frias De Paula","samuel frial":"Samuel Frias De Paula","sam frias de paula":"Samuel Frias De Paula",
  "sati ananda pimentel malespin":"Sati Ananda Pimentel Malespin","sati":"Sati Ananda Pimentel Malespin","sati pimentel":"Sati Ananda Pimentel Malespin","sati pimentel malespin":"Sati Ananda Pimentel Malespin","pimentel malespin, sati":"Sati Ananda Pimentel Malespin",
  "victor abner moscoso fernandez":"Victor Abner Moscoso Fernandez","victor":"Victor Abner Moscoso Fernandez","victor moscoso":"Victor Abner Moscoso Fernandez",
  "yessica montero urena":"Yessica Montero Urena","yessica":"Yessica Montero Urena","yessica montero":"Yessica Montero Urena","yessica mercedes montero":"Yessica Montero Urena",
  // Trisha Stalnaker — US/DR
  "ashley vasquez mena":"Ashley Vasquez Mena","ashley vasquez":"Ashley Vasquez Mena",
  "dorka frias lantigua":"Dorka Frias Lantigua","dorka frias":"Dorka Frias Lantigua","dorka":"Dorka Frias Lantigua",
  "felix caba jimenez":"Felix Caba Jimenez","felix caba":"Felix Caba Jimenez","felix jimenez":"Felix Caba Jimenez",
  "jaelene alejo rodriguez":"Jaelene Alejo Rodriguez","alejo rodriguez, jaelene":"Jaelene Alejo Rodriguez","jaelene alejo":"Jaelene Alejo Rodriguez","jaelene rodriguez":"Jaelene Alejo Rodriguez",
  "karen capellan tavarez":"Karen Capellan Tavarez","karen capellan":"Karen Capellan Tavarez",
  "kellie lester":"Kellie Lester",
  "kyle dye":"Kyle Dye",
  "rafael sencion sencion":"Rafael Sencion Sencion","rafael sencion":"Rafael Sencion Sencion","rafael sencion leon":"Rafael Sencion Sencion","sencion leon, rafael":"Rafael Sencion Sencion",
  "saira julian guzman":"Saira Julian Guzman",
  "taylor kidd":"Taylor Kidd",
  // Newell Godwin — US
  "adam murphy":"Adam Murphy",
  "tyler grant":"Tyler Grant",
  "marco tovar":"Marco Tovar",
  "alvin cole":"Alvin Cole",
  "matthew reedy":"Matthew Reedy",
  "jennifer koly":"Jennifer Koly",
  "kim mcdonald":"Kim Mcdonald",
  "jake tayler":"Jake Tayler",
  "benjamin sypher":"Benjamin Sypher",
  // Ara Dutt
  "daniel bhatt":"Daniel Bhatt",
  "giselle sharma":"Giselle Sharma",
  "mona minz":"Mona Minz",
  "jack kalra":"Jack Kalra",
  "rachael sahni":"Rachael Sahni",
  "brandon rayneau":"Brandon Rayneau",
  "annie daniel":"Annie Daniel",
  // New hires
  "lawrence ortiz guitierrez":"Lawrence Ortiz Guitierrez",
  "luisa rivera":"Luisa Rivera",
  "adherly fernandez sanchez":"Adherly Fernandez Sanchez",
  "nicole fray feliz":"Nicole Fray Feliz",
};

// CSMs who are no longer on the org chart but whose submitted revenue still counts toward TOTAL revenue on the
// Revenue tab (cards only). They never appear in any per-CSM list, team/region breakdown, leaderboard or detail.
// Key = canonical name (as produced by norm()), value = the coach whose team total they still roll into.
const FORMER_CSM_REVENUE = {
  "Yessica Montero Urena": "odirlm01@thryv.com",
};
const ROSTER = {
  "dave crisler":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "ellise payne":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "indu vijay":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "matt daly":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "nikita siepen-bowers":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "peter manalac":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "sakshi mahalwal":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "sylvia appla":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "tracy-ann gaudencio":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "warda gul":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "zoltan rudolf":{c:"aaron.taylor@thryv.com",t:"Team Aurorians",r:"CSMII",reg:"ANZ"},
  "alejandro rodriguez-medina":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "chelsea dingus":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "eric johnson":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "florence francois nova":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"DR"},
  "joseph guillermo carmona garcia":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"DR"},
  "misty decatur":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "sarah swanson":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "scott mather":{c:"chase.boyd@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "anthony yen":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "damita hill":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "deivis pena":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMI",reg:"DR"},
  "elianny tena antigua":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"DR"},
  "johnny cornielle":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"DR"},
  "juan liberato":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"DR"},
  "kennedy sanchez":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "luis aguasvivas peralta":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"DR"},
  "michael furlong":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "wilson mercedes":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"DR"},
  "yolanda ramirez":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "ashley shaffer":{c:"trisha.stalnaker@thryv.com",hc:"kendra.morelli@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "karissa hernandez":{c:"chase.boyd@thryv.com",hc:"kendra.morelli@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "karmita turner":{c:"odirlm01@thryv.com",hc:"kendra.morelli@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"US"},
  "katelyn ankrom":{c:"elizabeth.white@thryv.com",hc:"kendra.morelli@thryv.com",t:"White Wave Warriors",r:"CSMII",reg:"US"},
  "libby booher":{c:"chase.boyd@thryv.com",hc:"kendra.morelli@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "mj brielmann":{c:"odirlm01@thryv.com",hc:"kendra.morelli@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"US"},
  "mark velazquez":{c:"trisha.stalnaker@thryv.com",hc:"kendra.morelli@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "misti dixon":{c:"chase.boyd@thryv.com",hc:"kendra.morelli@thryv.com",t:"Boyd Scouts",r:"CSMII",reg:"US"},
  "stacy roers":{c:"trisha.stalnaker@thryv.com",hc:"kendra.morelli@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "steven saunders":{c:"odirlm01@thryv.com",hc:"kendra.morelli@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"US"},
  "darling danais santos taveras":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "heidi torres uribe":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "irina larianni molina molina":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "ironelis cabrera bautista":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "jathzelyn elizabeth fortuna paulino":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "juan sanchez":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "lisbeth gruning soriano":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "samuel frias de paula":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "sati ananda pimentel malespin":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "victor abner moscoso fernandez":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMII",reg:"DR"},
  "ashley vasquez mena":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "dorka frias lantigua":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "felix caba jimenez":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "jaelene alejo rodriguez":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "karen capellan tavarez":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "kellie lester":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "kyle dye":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "rafael sencion sencion":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "saira julian guzman":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"DR"},
  "taylor kidd":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMII",reg:"US"},
  "adam murphy":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "tyler grant":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "marco tovar":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "alvin cole":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "matthew reedy":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "jennifer koly":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "kim mcdonald":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "jake tayler":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  "benjamin sypher":{c:"newell.godwin@thryv.com",t:"The Newell Order",r:"CSMII",reg:"US"},
  // Ara Dutt's team — new (Dec 2026); region/role assumed, confirm
  "daniel bhatt":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "giselle sharma":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "mona minz":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "jack kalra":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "rachael sahni":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "brandon rayneau":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  "annie daniel":{c:"ara.dutt@thryv.com",t:"Team Dutt",r:"CSMI",reg:"ANZ"},
  // New hires (Nov 2026) — no data yet; role/region assumed, confirm
  "lawrence ortiz guitierrez":{c:"odirlm01@thryv.com",t:"The Dominican Dream Team",r:"CSMI",reg:"DR"},
  "luisa rivera":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMI",reg:"DR"},
  "adherly fernandez sanchez":{c:"elizabeth.white@thryv.com",t:"White Wave Warriors",r:"CSMI",reg:"DR"},
  "nicole fray feliz":{c:"trisha.stalnaker@thryv.com",t:"Analytics Anonymous",r:"CSMI",reg:"DR"},
};

// ── DEACTIVATED CSMs — filter out from all live data feeds ─────────────────
const DEACTIVATED_CSMS = new Set([
  "sidharta goris",
  "sidharta",
  "matt sword",
  "tyler popplewell",
  "tyler moeggenberg",
  "rossi valerio tejeda",
  "rossi valerio",
  "barbara larrosa presinal",
  "barb",
  "barbara larrosa",
  "jose gonzalez robles",
  "jose gonzalez",
  "robles",
  "april hall",
]);

function lk(n) { return n ? ROSTER[n.toLowerCase().trim()] || null : null; }
// Historical (Q2 Final / Q3 Final) coach lookup: reps temporarily reassigned carry hc = their coach at quarter end,
// so finished quarters keep matching Domo's coach totals. Current-quarter views keep using lk().
function lkHist(n) { const i = lk(n); return i && i.hc ? {...i, c:i.hc, t:(COACHES.find(c=>c.e===i.hc)||{}).t||i.t} : i; }

// Region-aware "now" — most of the roster is close enough to the app's
// default (viewer's own) timezone that this never mattered, but the ANZ
// team (Aaron Taylor's Team Aurorians) is 14-16 hours ahead depending on
// DST, which genuinely shifts which calendar day "today"/"yesterday" means
// for them relative to a US/DR-based viewer. Confirmed as a real issue:
// a call Nikita made on her own Sept 23 showed as "today" to a US viewer
// even after Australia had already rolled over to Sept 24.
const REGION_TIMEZONES = { ANZ: "Australia/Sydney" };
function getCsmTimezone(csmName) {
  const info = lk(csmName);
  return (info && REGION_TIMEZONES[info.reg]) || null;
}
// Returns a Date object whose getFullYear/getMonth/getDate/getHours etc.
// (all of which read the *runtime's* local timezone) will report the wall-
// clock values as they actually appear in `tz` right now — a standard
// trick for simulating "now, but elsewhere" without a date library.
function getNowInTimezone(tz) {
  if (!tz) return new Date();
  const now = new Date();
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: tz, year:"numeric", month:"2-digit", day:"2-digit",
    hour:"2-digit", minute:"2-digit", second:"2-digit", hour12:false,
  }).formatToParts(now);
  const get = t => parts.find(p=>p.type===t).value;
  const hour = get("hour")==="24" ? 0 : +get("hour");
  return new Date(+get("year"), +get("month")-1, +get("day"), hour, +get("minute"), +get("second"));
}
// Convenience wrapper — "now" as it appears for a specific CSM's own region,
// falling back to the viewer's own local time for everyone else.
function getNowForCsm(csmName) {
  return getNowInTimezone(getCsmTimezone(csmName));
}
function region(n) {
  const i = lk(n);
  if (i && i.reg) return i.reg;
  // alias entry may lack reg — try canonical name
  const canonical = norm(n);
  if (canonical !== n) {
    const i2 = lk(canonical);
    if (i2 && i2.reg) return i2.reg;
  }
  return null;
}
function stripDiacritics(s) { return String(s||"").normalize("NFD").replace(/[\u0300-\u036f]/g, ""); }
function norm(n) {
  const key = String(n||"").toLowerCase().trim();
  if (NAME_NORM[key]) return NAME_NORM[key];
  // Fallback: accented characters (á, é, í, ó, ú, ñ, etc.) are common in this
  // roster, and a source export using a different accent convention than
  // NAME_NORM's keys would otherwise silently fail this lookup entirely —
  // exactly what happened with "Deivis Peña" vs the alias table's "deivis
  // pena". Try again with diacritics stripped before giving up.
  const stripped = stripDiacritics(key);
  if (stripped !== key && NAME_NORM[stripped]) return NAME_NORM[stripped];
  const fz = fuzzyRosterName(stripped);
  if (fz) return fz;
  return String(n||"").trim();
}
// Last-resort name match for a source export that spells a CSM differently from the roster (e.g. "Victor Moscoso
// Fernandez" for "Victor Abner Moscoso Fernandez"): same first name, every word of the source name appears in exactly
// ONE roster name. Unique matches only, so two similar names can never be merged. Results are cached.
const _fuzzyNameCache = new Map();
function fuzzyRosterName(key) {
  if (_fuzzyNameCache.has(key)) return _fuzzyNameCache.get(key);
  let out = null;
  const toks = key.replace(/[.,()]/g," ").split(/\s+/).filter(Boolean);
  if (toks.length >= 2) {
    const hits = [];
    for (const rk of Object.keys(ROSTER)) {
      const rt = stripDiacritics(rk).split(/\s+/);
      if (rt[0] === toks[0] && toks.every(t => rt.includes(t))) hits.push(rk);
    }
    if (hits.length === 1) out = NAME_NORM[hits[0]] || hits[0].replace(/\b\w/g, c=>c.toUpperCase());
  }
  _fuzzyNameCache.set(key, out);
  return out;
}
function dispName(n) {
  if (!n) return n;
  if (n === "Merve (MJ) Brielmann") return "MJ Brielmann";
  return n;
}
function pm(v) { const x = parseFloat(String(v||0).replace(/[$,]/g,"")); return isNaN(x) ? 0 : x; }
function pn(v) { const x = parseFloat(String(v||0).replace(/,/g,"")); return isNaN(x) ? 0 : x; }
function pp(v) { return isNaN(v)||v==null ? "--" : (v*100).toFixed(1)+"%"; }
function fd(n) { return "$"+Number(n).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}); }
function fk(n) { return n>=1000 ? "$"+(n/1000).toFixed(1).replace(/\.0$/,"")+"k" : "$"+Math.round(n); }
function bc(v,hi,lo) { return v>=hi ? "#16a34a" : v>=lo ? "#d97706" : "#dc2626"; }
function pc(p) { return p>=0.9 ? "#16a34a" : p>=0.5 ? "#d97706" : p>0 ? "#dc2626" : "#888"; }
function st(t) { return (t||"").replace("The ","").replace("Team ",""); }

// ── CSV PARSER ─────────────────────────────────────────────────────────────
function parseCSVLine(line) {
  const result = []; let cur = "", inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') { if (inQ && line[i+1]==='"'){cur+='"';i++;} else inQ=!inQ; }
    else if (ch===',' && !inQ) { result.push(cur.trim()); cur=""; }
    else cur += ch;
  }
  result.push(cur.trim()); return result;
}

async function fetchCSV(url, _isRetry=false) {
  try {
    // fetch() has no default timeout in browsers — a request that hangs
    // (no response, no error, just silence, which is exactly what Google's
    // rate limiting can look like) would otherwise block this promise
    // forever. Since batchedAll awaits each batch sequentially, one hung
    // request stalls the entire rest of the load, not just this one source.
    // 40s (not the original 15s) because CSV_Q3_BILLING_DETAIL alone has
    // grown past 11,000 rows — a real, large export that legitimately needs
    // more than 15s to generate and download, especially this deep into a
    // 29-item sequential batch. The Q3 BoB (Billing) tab going silently
    // empty despite the sheet itself being correctly published and fetchable
    // on its own is exactly what this too-short timeout would cause.
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 40000);
    let res;
    try {
      res = await fetch(url, { signal: controller.signal });
    } finally {
      clearTimeout(timeoutId);
    }
    if (!res.ok) throw new Error("HTTP "+res.status);
    const text = await res.text();
    if (!text||text.includes("<!DOCTYPE")) throw new Error("bad response");
    const lines = text.split("\n").filter(l=>l.trim());
    if (lines.length < 2) return [];
    const headers = parseCSVLine(lines[0]);
    const rows = [];
    for (let i=1; i<lines.length; i++) {
      const vals = parseCSVLine(lines[i]);
      if (!vals.some(v=>v)) continue;
      const obj = {};
      headers.forEach((h,j) => { obj[h.trim()] = (vals[j]||"").trim(); });
      rows.push(obj);
    }
    console.log("CSV from "+url.slice(-30)+":", rows.length, "rows");
    return rows;
  } catch (e) {
    // This failure mode is usually transient — Google briefly rate-limits a
    // burst of concurrent requests to the same published sheet and serves a
    // ServiceLogin redirect instead of CSV, or (per the timeout above) the
    // connection just hangs. A short pause and one retry often succeeds
    // where the immediate request didn't.
    const reason = e.name === "AbortError" ? "timeout after 40s" : e.message;
    console.warn("CSV fetch failed ("+reason+") for "+url.slice(-30)+(_isRetry?", giving up":", retrying once"));
    if (!_isRetry) {
      await new Promise(r=>setTimeout(r, 1200));
      return fetchCSV(url, true);
    }
    throw e;
  }
}

// ── DATA MAPPERS ───────────────────────────────────────────────────────────

// Validate that a parsed name is actually a real CSM in our roster.
// This prevents free-text notes, account names, cadence names, or other
// stray data from being treated as CSM names.
function isValidCSM(name) {
  if (!name || name.length < 4) return false;
  // Filter out deactivated CSMs
  if (DEACTIVATED_CSMS.has(name.toLowerCase().trim())) return false;
  // Must resolve to a known ROSTER entry (exact or via NAME_NORM alias)
  if (ROSTER[name.toLowerCase().trim()]) return true;
  // Also allow if norm() mapped it to a canonical name that's in ROSTER
  const normed = norm(name);
  return !!ROSTER[normed.toLowerCase().trim()];
}

// Starting Q4 2026, revenue submissions moved from JotForm to Microsoft
// Forms (a new "New Revenue" tab) — genuinely different column names, but
// the same underlying concepts. Rather than touch mapRev (or any of the
// other places that already correctly parse the old schema), this
// translates each new-form row into the exact old-form field names mapRev
// expects, so the translated rows can simply be concatenated with the
// historical JotForm rows and flow through completely unchanged logic.
// Confirmed directly against a real export: the new form has one unified
// "Integration" name field and one unified "Revenue Added" amount field,
// with "Type of Integration" (confirmed using the exact same three values
// as the old form: "Monthly Recurring Revenue" / "One-Time Revenue" /
// "Non-Revenue") determining which old-form bucket they belong in. The
// new form's own type-specific columns ("Monthly Recurring Revenue
// Integration", etc.) were blank on every real submission checked, so
// they aren't used here.
// Reads one row of the "New Revenue" sheet (Microsoft Forms export) tolerantly: headers are matched after
// trimming / lower-casing (exports pick up stray spaces and non-breaking spaces), and the integration type is
// matched by keyword rather than exact text, so a small wording change in the form can't silently zero the row.
function parseNewRevRow(r) {
  const clean = k => String(k).replace(/\u00a0/g," ").trim().toLowerCase();
  const map = {}; Object.keys(r||{}).forEach(k => { map[clean(k)] = r[k]; });
  const pick = (...res) => {
    for (const re of res) {
      const k = Object.keys(map).find(k => re.test(k));
      if (k!==undefined && String(map[k]).trim()!=="") return map[k];
    }
    return "";
  };
  const typeRaw = String(pick(/^type of integration$/, /type of integration/, /^integration type$/)).trim();
  const t = typeRaw.toLowerCase();
  const bucket = /non[\s-]?rev/.test(t) ? "nr" : /monthly|recurring|\bmrr\b/.test(t) ? "mrr" : /one[\s-]?time|\botr\b/.test(t) ? "otr" : "";
  const csmRaw = String(pick(/csm name \(as it appears in salesforce\)/, /^csm name/, /^csm$/, /^name$/)).trim();
  return {
    csm: csmRaw.includes(",") ? normalizeSFCsmName(csmRaw) : csmRaw,
    team: pick(/^csm team/, /csm team/),
    biz: pick(/^business name$/, /business name/),
    thryvId: pick(/^thryv id$/, /thryv id/),
    eid: pick(/kgen\/enterprise id/, /enterprise id/),
    quarter: pick(/^quarter for consideration$/, /quarter for consideration/, /^quarter$/),
    typeRaw, bucket,
    integration: String(pick(/^integration$/, /^integration name$/)).trim(),
    revenue: pick(/^revenue added$/, /revenue added/, /^revenue$/),
    submittedAt: pick(/completion time/, /^submitted/, /^start time$/),
  };
}

function translateNewRevenueForm(rows) {
  if (!rows || rows.length === 0) return [];
  return rows.map(r => {
    const p = parseNewRevRow(r);
    const out = {
      "CSM Name": p.csm,
      "CSM Team!": p.team,
      "Business Name": p.biz,
      "Thryv ID": p.thryvId,
      "Enterprise ID": p.eid,
      "Quarter for Consideration": p.quarter,
      "Type of Integration": p.typeRaw,
      "MRR $ Added": "", "OTR $ Added": "",
      "MRR Integration": "", "One-Time Revenue Integrations": "", "Non-Revenue Integrations": "",
      "Submitted At": p.submittedAt,
    };
    if (p.bucket === "mrr") { out["MRR $ Added"] = p.revenue; out["MRR Integration"] = p.integration; }
    else if (p.bucket === "otr") { out["OTR $ Added"] = p.revenue; out["One-Time Revenue Integrations"] = p.integration; }
    else if (p.bucket === "nr") { out["Non-Revenue Integrations"] = p.integration; }
    return out;
  });
}

// Freshness / health of the New Revenue feed, shown at the top of the Revenue tab so "is it updating?" can be
// answered at a glance: how many rows came back, how many were usable, the newest submission, and any rows skipped.
function summarizeNewRevenue(rawRows) {
  const rows = rawRows || [];
  const parsed = rows.map(parseNewRevRow);
  const usable = parsed.filter(p => p.csm && p.bucket && (p.bucket==="nr" || String(p.revenue).trim()!==""));
  const unknown = {}; parsed.forEach(p => { if (!p.bucket) { const k = p.typeRaw || "(blank type)"; unknown[k] = (unknown[k]||0)+1; } });
  const noCsm = parsed.filter(p => !p.csm).length;
  let latest = null;
  parsed.forEach(p => { const sr = toSerial(p.submittedAt); if (sr!=null && (latest==null || sr>latest)) latest = sr; });
  return {
    rows: rows.length, usable: usable.length, noCsm,
    unknownTypes: Object.entries(unknown).slice(0,3).map(([k,v])=>k+" ("+v+")"),
    latest: latest!=null ? fmtXlDateTime(latest) : "",
    headers: rows.length ? Object.keys(rows[0]).slice(0,14) : [],
  };
}

function mapRev(rows) {
  const by = {};
  rows.forEach(r => {
    const raw = r["CSM Name"]||r["csm name"]||r["csm_name"]||"";
    const name = norm(raw.trim());
    if (!name || !isValidCSM(raw.trim())) return;
    // Support both old and new JotForm column name variations
    const mrr  = pm(r["MRR $ Added"]||r["MRR $"]||r["MRR"]||0);
    const otr  = pm(r["OTR $ Added"]||r["OTR $"]||r["OTR"]||0);
    // Computed directly from MRR + OTR rather than trusting "Total Revenue
    // Added" — that derived column can be left blank on a submission even
    // when OTR/MRR are correctly filled in, silently dropping real revenue.
    const total = mrr + otr;
    const team = r["CSM Team!"]||r["CSM Team! "]||r["csm_team"]||"";
    const nr   = (r["Non-Revenue Integrations"]||r["Non Revenue Integrations"]||"").trim();
    const biz  = (r["Business Name"]||r["business_name"]||"").trim();
    const intType = r["Type of Integration"]||r["type_of_integration"]||"";
    const mrrInt  = r["MRR Integration"]||r["mrr_integration"]||"";
    const quarter = (r["Quarter for Consideration"]||r["Quarter"]||"").trim();
    if (!by[name]) by[name] = {name, team, mrr:0, otr:0, total:0, nonrev:0, accts:[], quarters:new Set()};
    by[name].mrr   += mrr;
    by[name].otr   += otr;
    by[name].total += total;
    if (nr) by[name].nonrev++;
    if (quarter) by[name].quarters.add(quarter);
    if (biz) by[name].accts.push({
      b: biz,
      t: intType,
      m: mrr,
      o: otr,
      n: nr,
      mi: mrrInt,
      q: quarter,
    });
  });
  return Object.values(by);
}

function mapEmail(rows) {
  const by = {};
  rows.forEach(r => {
    const raw = r["Touchpoint: Owner Name \u2191"]||r["Touchpoint: Owner Name"]||r["Name"]||"";
    const name = norm(raw.trim());
    if (!name||name==="Total"||!isValidCSM(raw.trim())) return;
    if (!by[name]) by[name] = {name, sent:0, uniqueOpens:0, replies:0};
    by[name].sent        += pn(r["Sum of Emails Sent"]||r["Emails Sent"]||0);
    by[name].uniqueOpens += pn(r["Sum of Unique Opens"]||r["Unique Opens"]||0);
    by[name].replies     += pn(r["Sum of Email Replies"]||r["Email Replies"]||0);
  });
  return Object.values(by).map(d => ({
    name: d.name,
    sent: d.sent,
    openRate: d.sent > 0 ? Math.min(d.uniqueOpens/d.sent, 1) : 0,
    replyRate: d.sent > 0 ? Math.min(d.replies/d.sent, 1) : 0,
  }));
}

function mapCadence(rows) {
  const by = {};
  let currentCSM = "";

  // The new report format has:
  //   - Several metadata rows at top before real headers
  //   - CSM name only on the FIRST row of their group (carry-forward)
  //   - Subtotal rows: col "Touchpoint: Record Type" = "Subtotal" or col "" = "Subtotal"/"Count"
  //   - Real data rows have a Status value (Completed, In Progress, Skipped, Removed)
  // Both old flat format and new grouped format are handled here.

  const SKIP_STATUSES = new Set(["Removed"]);
  const SUBTOTAL_MARKERS = new Set(["Subtotal","Count","Sum","Grand Total"]);

  rows.forEach(r => {
    // Detect subtotal/metadata rows — skip them
    const allVals = Object.values(r).map(v => String(v||"").trim());
    if (allVals.some(v => SUBTOTAL_MARKERS.has(v))) return;

    // Try to get CSM name — new format uses "Touchpoint: Owner Name  ↑" (double space + arrow)
    const rawName = (
      r["Touchpoint: Owner Name  \u2191"] ||  // new format (double space)
      r["Touchpoint: Owner Name \u2191"]  ||  // old format (single space)
      r["Touchpoint: Owner Name"]         ||
      r["name"] || r["Name"] || ""
    ).trim();

    // If this row has a valid CSM name, update currentCSM
    if (rawName && rawName !== "None" && rawName !== "") {
      const candidate = norm(rawName);
      if (isValidCSM(rawName)) currentCSM = candidate;
    }

    // Status tells us what happened
    const status = (r["Cadence Member: Status"] || r["Status"] || "").trim();

    // Must have a status and a current CSM to count
    if (!status || !currentCSM) return;
    // Skip pure metadata rows that have no meaningful status
    if (SUBTOTAL_MARKERS.has(status)) return;

    if (!by[currentCSM]) by[currentCSM] = {name:currentCSM, total:0, completed:0, removed:0, skipped:0};
    by[currentCSM].total++;

    if (status === "Removed") {
      by[currentCSM].removed++;
    } else if (status === "Skipped") {
      by[currentCSM].skipped++;
    } else {
      // Completed, In Progress with outcome, etc. all count as completed touchpoints
      by[currentCSM].completed++;
    }
  });

  return Object.values(by).map(d => {
    const pct = d.total > 0 ? d.completed / d.total : 0;
    return {name: d.name, total: d.total, pct};
  }).filter(d => d.total > 0);
}


function mapDue(rows) {
  const by = {};
  // Exact column names confirmed from sheet screenshot:
  // Col A: "Touchpoint: Touchpoint Name"  e.g. "Highlight Video", "Email"
  // Col B: "Due Date/Time"                e.g. "6/11/2026 8:00"
  // Col C: "Overdue"                      1 = overdue
  // Col F: "New Today"                    1 = new today
  // Col H: "Cadence Member: Account"      account/business name
  // Col I: "Cadence Member: Assigned"     CSM name
  rows.forEach(r => {
    const raw = (r["Cadence Member: Assigned"] || "").trim();
    if (!raw) return;
    const name = norm(raw) || raw;
    if (!name || name.length < 3) return;
    if (!isValidCSM(raw)) return;

    const taskType = (r["Touchpoint: Touchpoint Name"] || r["Touchpoint: Record Type"] || "Task").trim();
    const dueRaw   = (r["Due Date/Time"] || "").trim();
    const acctName = (r["Cadence Member: Account"] || "").trim();
    const ov = String(r["Overdue"] || "").trim();
    const nt = String(r["New Today"] || "").trim();
    const isOverdue  = ov === "1" || ov.toLowerCase() === "true";
    const isNewToday = nt === "1" || nt.toLowerCase() === "true";

    // Format due date nicely e.g. "6/11/2026 8:00" → "6/11/2026"
    const dueDateStr = dueRaw ? dueRaw.split(" ")[0] : "";

    if (!by[name]) by[name] = {name, due:0, overdue:0, newToday:0, accounts:{}};
    by[name].due++;
    if (isOverdue)  by[name].overdue++;
    if (isNewToday) by[name].newToday++;

    // Group tasks by account so CSM detail can show them
    if (acctName) {
      if (!by[name].accounts[acctName]) by[name].accounts[acctName] = [];
      by[name].accounts[acctName].push({
        t: taskType,
        due: dueDateStr,
        ov: isOverdue,
        nw: isNewToday,
      });
    }
  });
  console.log("[mapDue]", Object.keys(by).length, "CSMs,",
    Object.values(by).reduce((s,c)=>s+c.overdue,0), "overdue,",
    Object.values(by).reduce((s,c)=>s+c.due,0), "total due");
  return Object.values(by);
}

function mapOnTime(rows) {
  const by = {};
  rows.forEach(r => {
    const raw = r["Cadence Member: Assigned"]||r["Assigned"]||r["CSM"]||"";
    const name = norm(raw.trim());
    if (!name||!isValidCSM(raw.trim())) return;
    if (!by[name]) by[name] = {name, total:0, onTime:0};
    by[name].total++;
    if ((r["Completed On Time?"]||r["On Time"]||"").trim()==="1") by[name].onTime++;
  });
  return Object.values(by).map(d => ({
    name: d.name,
    total: d.total,
    onTime: d.onTime,
    pct: d.total > 0 ? d.onTime/d.total : 0,
  })).filter(d=>d.total>=1);
}

// Per-account on-time breakdown, from the same CSV_ONTIME source as
// mapOnTime above — this is the live replacement for what used to be the
// hardcoded CAD_ACCTS table (frozen at May/June 2026 dates). Confirmed live
// structure (2026-08): Cadence Member: Cadence Name, Status, Touchpoint:
// Record Type, Touchpoint: Touchpoint Name, Cadence Member: Account, Due
// Date/Time, Completed/Removed Datetime, Completed On Time?, Cadence
// Member: Assigned. Returns {csmName: [{n:accountName, ott, oto}, ...]},
// same shape the "On-time history" table already expects.
function mapOnTimeByAccount(rows) {
  const by = {}; // csmName -> { accountName -> {ott, oto} }
  (rows||[]).forEach(r => {
    const raw = r["Cadence Member: Assigned"]||r["Assigned"]||r["CSM"]||"";
    const name = norm(raw.trim());
    if (!name||!isValidCSM(raw.trim())) return;
    const account = String(r["Cadence Member: Account"]||r["Account"]||"").trim();
    if (!account) return;
    if (!by[name]) by[name] = {};
    if (!by[name][account]) by[name][account] = {ott:0, oto:0};
    by[name][account].ott++;
    if ((r["Completed On Time?"]||r["On Time"]||"").trim()==="1") by[name][account].oto++;
  });
  const result = {};
  Object.entries(by).forEach(([name, accts]) => {
    result[name] = Object.entries(accts).map(([n,v]) => ({n, ott:v.ott, oto:v.oto}));
  });
  return result;
}

// ── PARSE SKIPPED CADENCES (Continued After 4th Reschedule) ──────────────────
// Sheet columns (from screenshot):
//   C = Outcome, E = Account, F = Skipped Touchpoints, G = Touchpoint: Owner Name
// ── PARSE MC / BC CHURN ───────────────────────────────────────────────────────
// ── PARSE DAILY CHURN ALERTS ──────────────────────────────────────────────────
function mapChurnAlerts(rows) {
  if (!rows || rows.length === 0) return [];
  return rows.map(r => ({
    date:    String(r["alert_date"]||r[0]||"").trim(),
    type:    String(r["type"]||r[1]||"").trim(),
    csm:     norm(String(r["csm_name"]||r[2]||"").trim()),
    coach:   String(r["coach"]||r[3]||"").trim(),
    account: String(r["account_name"]||r[4]||"").trim(),
    status:  String(r["status"]||r[5]||"new").trim(),
  })).filter(r => r.date && r.account && r.csm)
     .sort((a,b) => b.date.localeCompare(a.date));
}

function mapChurn(rows) {
  // Columns: CSM Coach, CSM Name, Account Name, Active Accounts, Canceled, % Churn
  const by = {};
  rows.forEach(r => {
    const csm  = String(r["CSM Name"]||r["csm_name"]||"").trim();
    const acct = String(r["Account Name"]||r["Account"]||"").trim();
    const canceled = parseFloat(r["Canceled"]||0)||0;
    const active   = parseFloat(r["Active MC Accounts Assigned Last 13 Months"]||r["Active BC Accounts Assigned Last 13 Months"]||r["Active"]||0)||0;
    if (!csm || /TOTAL|GRAND/i.test(csm)) return;
    if (!by[csm]) by[csm] = {active:0, canceled:0, accts:[]};
    by[csm].active   += active;
    by[csm].canceled += canceled;
    if (canceled > 0 && acct && !by[csm].accts.includes(acct)) by[csm].accts.push(acct);
  });
  return by;
}

// ── QA PARSER ──────────────────────────────────────────────────────────────
// Parses QA sheets — one row per CSM per month
// Handles both "2026-04" and "April" / "April 2026" month formats
function parseMonthKey(raw) {
  if (!raw) return null;
  const s = String(raw).trim();
  // Already YYYY-MM format
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  // MM/DD/YYYY or M/D/YYYY (Google Sheets date format e.g. "6/1/2026")
  const slashMatch = s.match(/^(\d{1,2})\/\d{1,2}\/(\d{4})$/);
  if (slashMatch) {
    const mo = slashMatch[1].padStart(2,"0");
    return slashMatch[2] + "-" + mo;
  }
  // "April 2026" or "April"
  const months = {january:"01",february:"02",march:"03",april:"04",may:"05",june:"06",
    july:"07",august:"08",september:"09",october:"10",november:"11",december:"12"};
  const lo = s.toLowerCase();
  const mo = Object.keys(months).find(m => lo.includes(m));
  if (!mo) return null;
  const yearMatch = s.match(/\d{4}/);
  const year = yearMatch ? yearMatch[0] : "2026";
  return year + "-" + months[mo];
}

function formatMonthLabel(key) {
  if (!key) return "";
  const [y, m] = key.split("-");
  const names = ["","January","February","March","April","May","June",
    "July","August","September","October","November","December"];
  return (names[parseInt(m)]||m) + " " + y;
}

function mapQA(rows, type) {
  // type: "mc" | "ss"
  if (!rows || rows.length === 0) return {};
  console.log("[mapQA "+type+"] rows:", rows.length, "keys:", Object.keys(rows[0]));

  const MC_CRITERIA  = ["pre_kickoff_email","defined_csm_role","presented_journey_deck",
    "confirmed_priorities","next_call_agenda","provided_actionable_task","wrapup_email"];
  const SS_CRITERIA  = ["rapport_building","presented_journey_deck","agenda_open_items",
    "next_call_agenda","provided_actionable_task","wrapup_email","cer_notes"];
  const CRITERIA = type === "mc" ? MC_CRITERIA : SS_CRITERIA;

  // Also support flexible column name matching
  const MC_ALIASES = {
    "pre_kickoff_email":["pre_kickoff_email","pre-kickoff email","pre kickoff email","pre activation email","pre-activation email"],
    "defined_csm_role":["defined_csm_role","defined csm role"],
    "presented_journey_deck":["presented_journey_deck","presented journey deck"],
    "confirmed_priorities":["confirmed_priorities","confirmed priorities"],
    "next_call_agenda":["next_call_agenda","next call agenda"],
    "provided_actionable_task":["provided_actionable_task","provided actionable task"],
    "wrapup_email":["wrapup_email","wrap-up email","wrap up email","wrapup email"],
  };
  const SS_ALIASES = {
    "rapport_building":["rapport_building","rapport building"],
    "presented_journey_deck":["presented_journey_deck","presented journey deck"],
    "agenda_open_items":["agenda_open_items","agenda / open items / client tasks","agenda open items","agenda/open items"],
    "next_call_agenda":["next_call_agenda","next call agenda"],
    "provided_actionable_task":["provided_actionable_task","provided actionable task"],
    "wrapup_email":["wrapup_email","wrap-up email","wrap up email","wrapup email"],
    "cer_notes":["cer_notes","cer notes"],
  };
  const ALIASES = type === "mc" ? MC_ALIASES : SS_ALIASES;

  // Build lowercase key map for flexible matching
  const colMap = {}; // canonical -> actual csv key
  if (rows.length > 0) {
    const keys = Object.keys(rows[0]).map(k => k.toLowerCase().trim());
    Object.entries(ALIASES).forEach(([canon, variants]) => {
      const match = variants.find(v => keys.includes(v.toLowerCase()));
      if (match) {
        const actual = Object.keys(rows[0]).find(k => k.toLowerCase().trim() === match.toLowerCase());
        if (actual) colMap[canon] = actual;
      }
    });
  }

  const pf = v => {
    if (v === null || v === undefined || String(v).trim() === "" || 
        String(v).toLowerCase() === "n/a" || String(v).toLowerCase() === "na") return null;
    const s = String(v).replace(/%/g,"").trim();
    const x = parseFloat(s);
    if (isNaN(x)) return null;
    // Convert percentages > 1 to decimal
    return x > 1 ? x/100 : x;
  };

  // {month: {csm: {audits, total, criteria...}}}
  const by = {};

  // Log first row keys to debug
  if (rows.length > 0) { const r0=rows[0]; console.log("[mapQA "+type+"] ALL keys+vals:", Object.entries(r0).map(([k,v])=>JSON.stringify(k)+":"+JSON.stringify(String(v||"").slice(0,20)))); }

  rows.forEach(r => {
    const vals = Object.values(r);
    // Col A header is blank in the sheet — CSV key will be empty string or undefined
    const monthRaw = String(r["month"]||r["Month"]||r["MONTH"]||r[""]||r[" "]||vals[0]||"").trim();
    const month = parseMonthKey(monthRaw);
    if (!month) return;

    const csmRaw = String(r["csm_name"]||r["CSM Name"]||r["CSM"]||r["Name"]||
      r["Full Name"]||r["CSM name"]||vals[1]||"").trim();
    const csm = norm(csmRaw) || csmRaw;
    if (!csm || csm.length < 2 || csm === month) return;

    const audits = parseInt(r["audits"]||r["Audits"]||r["# of Audits"]||r["# of\nAudits"]||vals[2]||0)||0;
    const total  = pf(r["total_achievement"] || r["Total Achievement"] ||
      Object.entries(r).find(([k])=>k.toLowerCase().includes("total")&&k.toLowerCase().includes("achieve"))?.[1] ||
      vals[3] || 0);

    if (!by[month]) by[month] = {};
    const entry = {audits, total, criteria:{}};
    // MC positional: cols 4-10 = criteria; SS positional: cols 4-10 = criteria
    const criteriaStartCol = 4;
    CRITERIA.forEach((c, idx) => {
      const key = colMap[c];
      if (key) {
        entry.criteria[c] = pf(r[key]);
      } else {
        // Try flexible name match
        const direct = Object.keys(r).find(k => k.toLowerCase().replace(/[^a-z]/g,"").includes(c.replace(/_/g,"")));
        if (direct) {
          entry.criteria[c] = pf(r[direct]);
        } else {
          // Positional fallback
          entry.criteria[c] = pf(vals[criteriaStartCol + idx]);
        }
      }
    });
    by[month][csm] = entry;
  });

  const months = Object.keys(by).sort();
  console.log("[mapQA "+type+"] months:", months, "CSMs in latest:", months.length > 0 ? Object.keys(by[months[months.length-1]]).length : 0);
  return by;
}

// ── CALLS / BOOKINGS PARSER ────────────────────────────────────────────────
// Accepts raw Thryv bookings export: Appointment Time, Staff Name, Service Name, Status
// Groups by CSM + week + service category
function normalizeService(raw) {
  const s = (raw||"").toLowerCase();
  if (s.includes("continuation"))          return "Continuation Call";
  if (s.includes("kickoff"))               return "Kickoff Call";
  if (s.includes("set up")||s.includes("setup")||s.includes("onboarding")) return "Set Up Call";
  if (s.includes("strategy"))              return "Strategy Session";
  if (s.includes("franchise"))             return "Franchise";
  if (s.includes("implementation"))        return "Implementation";
  if (s.includes("keap"))                  return "Keap";
  if (s.includes("integrated"))            return "Integrated Onboarding";
  if (s.includes("design review"))         return "Website Design Review"; // must come before the generic website check below — "Website Design Review" contains "website" too, so it would otherwise be swallowed into the general bucket
  if (s.includes("website"))                 return "Website Call";
  return "Other";
}

function weekStart(dateStr) {
  // Returns Monday of the week as YYYY-MM-DD (local time, not UTC)
  const d = new Date(dateStr);
  if (isNaN(d)) return null;
  const day = d.getDay(); // 0=Sun, local time
  const diff = (day === 0) ? -6 : 1 - day; // back to Monday
  d.setDate(d.getDate() + diff);
  // Use local date parts — avoids UTC offset shifting the day
  const yyyy = d.getFullYear();
  const mm   = String(d.getMonth() + 1).padStart(2, "0");
  const dd   = String(d.getDate()).padStart(2, "0");
  return yyyy + "-" + mm + "-" + dd;
}

// ── SHARED DATE FILTER UTILITIES (used by Calls tab + Overview tab) ────────
// Parse a YYYY-MM-DD string as local midnight, not UTC, so date-picker
// values line up exactly with stored day keys regardless of timezone.
function parseLocalDate(d) {
  if (!d) return new Date(NaN);
  const parts = String(d).split("-");
  if (parts.length === 3) return new Date(+parts[0], +parts[1]-1, +parts[2]);
  return new Date(d);
}

// Returns {from: Date|null, to: Date|null} for a named range relative to
// the latest known date in the data (so "yesterday" means relative to the
// most recent snapshot/call date, not the browser's real-world today).
function getDateRange(filterKey, latestDate, customFrom, customTo) {
  const latest = latestDate instanceof Date ? latestDate : parseLocalDate(latestDate);
  const endOfDay = d => { const x = new Date(d); x.setHours(23,59,59,999); return x; };
  if (filterKey === "yesterday") {
    const y = new Date(latest); y.setDate(y.getDate()-1);
    return { from: y, to: endOfDay(y) };
  }
  if (filterKey === "this_week") {
    const ws = parseLocalDate(weekStart(latest.toISOString ? latest : latest));
    return { from: ws, to: endOfDay(latest) };
  }
  if (filterKey === "last_week") {
    const wkAgo = new Date(latest); wkAgo.setDate(wkAgo.getDate()-7);
    return { from: wkAgo, to: endOfDay(latest) };
  }
  if (filterKey === "last_month") {
    const moAgo = new Date(latest); moAgo.setMonth(moAgo.getMonth()-1);
    return { from: moAgo, to: endOfDay(latest) };
  }
  if (filterKey === "last_quarter") {
    const qAgo = new Date(latest); qAgo.setMonth(qAgo.getMonth()-3);
    return { from: qAgo, to: endOfDay(latest) };
  }
  // Calendar quarters — Q1=Jan-Mar, Q2=Apr-Jun, Q3=Jul-Sep, Q4=Oct-Dec
  const qMatch = filterKey.match(/^(Q[1-4])(?:\s+(\d{4}))?$/i);
  if (qMatch) {
    const qMap = {Q1:[0,2], Q2:[3,5], Q3:[6,8], Q4:[9,11]};
    const [startMo, endMo] = qMap[qMatch[1].toUpperCase()] || [0,2];
    const yr = qMatch[2] ? parseInt(qMatch[2]) : latest.getFullYear();
    const from = new Date(yr, startMo, 1);
    const to   = new Date(yr, endMo + 1, 0, 23, 59, 59, 999); // last day of quarter
    return { from, to };
  }
  if (filterKey === "ytd") {
    const from = new Date(latest.getFullYear(), 0, 1);
    return { from, to: endOfDay(latest) };
  }
  if (filterKey === "custom" && customFrom && customTo) {
    return { from: parseLocalDate(customFrom), to: endOfDay(parseLocalDate(customTo)) };
  }
  return { from: null, to: null }; // "all" / unrecognized = no filtering
}

// ── CALL BOOKINGS: one row per booking event ──────────────────────────────────────────────────────────────
// The booking export doesn't always update the old row when a client reschedules, so the same appointment can
// appear several times and an old "Scheduled" row can outlive the call it was for. Rules, applied everywhere
// calls are counted or listed:
//   1. The same booking (time + client email + service) appearing more than once is one booking; the
//      most final status wins (Completed > No Show > Cancelled > Scheduled).
//   2. A booking still marked Scheduled whose time has already passed was RESCHEDULED — the real appointment is a
//      later booking that may not be on the report yet — so it is dropped, not shown as a stale "Scheduled".
//   3. Several still-upcoming Scheduled bookings for the same client + CSM + service on the same day are the
//      same appointment moved around: only the latest one is kept.
const CALL_STATUS_PRIORITY = {completed:4, "no show":3, cancelled:2, scheduled:1};
function callStatusKey(raw) {
  const t = String(raw||"").toLowerCase().trim();
  if (t.includes("complet")) return "completed";
  if (t.includes("no show") || t.includes("noshow") || t.includes("no-show")) return "no show";
  if (t.includes("cancel")) return "cancelled";
  if (t.includes("schedul") || t.includes("created")) return "scheduled";
  return null;
}
function resolveCallBookings(entries, now) {
  const nowMs = (now || new Date()).getTime();
  const byBooking = new Map();
  entries.forEach(e => {
    const k = [e.time, e.email || e.svcRaw, e.svc].join("|");
    const ex = byBooking.get(k);
    if (!ex || e.priority >= ex.priority) byBooking.set(k, e);
  });
  let out = [...byBooking.values()].filter(e => !(e.statusKey === "scheduled" && e.time < nowMs));
  const dayGroup = e => [e.csm, e.email || e.svcRaw, e.svc, e.dayKey].join("|");
  const latest = new Map();
  out.forEach(e => { if (e.statusKey!=="scheduled") return; const k = dayGroup(e); const ex = latest.get(k); if (!ex || e.time > ex.time) latest.set(k, e); });
  return out.filter(e => e.statusKey !== "scheduled" || latest.get(dayGroup(e)) === e);
}

function mapCalls(rows) {
  if (!rows || rows.length === 0) return {};
  console.log("[mapCalls] rows:", rows.length, "first keys:", Object.keys(rows[0]));
  // Log ALL field values in first row to find status field
  if (rows.length > 1) {
    const r1 = rows[1];
    console.log("[mapCalls] ALL fields in row 1:", Object.entries(r1).map(([k,v])=>k+":"+JSON.stringify(String(v||"").substring(0,30))));
    const statusFields = Object.entries(r1).filter(([k,v])=>
      String(v||"").toLowerCase().includes("complet")||
      String(v||"").toLowerCase().includes("no show")||
      String(v||"").toLowerCase().includes("cancel")
    );
    console.log("[mapCalls] status-bearing fields:", statusFields.map(([k,v])=>k+"="+v));
  }

  // {csmName: {week: {service: {completed, noShow}}}}
  const by = {};

  // ── Status priority: terminal statuses beat Scheduled ──
  const STATUS_PRIORITY = {completed:4, "no show":3, cancelled:2, scheduled:1, created:1};

  // ── Pass 1: parse every row into a keyed map for dedup ──
  // Dedup key = "apptTime|clientEmail|service" — unique per booking
  // If same key appears twice (Scheduled in one upload, Completed in next), keep highest priority
  const entries = []; // one per booking row; resolved by resolveCallBookings

  rows.forEach(r => {
    const apptTime = String(r["Appointment Time"] || r["appointment_time"] || r["week"] || "").trim();
    const staffRaw = String(r["Staff Name"] || r["Staff"] || r["csm_name"] || r["Assigned To"] || "").trim();
    const svcRaw   = String(r["Service Name"] || r["Service"] || r["service_type"] || r["Appointment Type"] || "").trim();
    const emailRaw = String(r["Client Email"] || r["email"] || "").trim().toLowerCase();

    if (!staffRaw || !apptTime) return;

    const csm = norm(staffRaw) || staffRaw;
    const apptDate = new Date(apptTime);
    const dayKey = !isNaN(apptDate)
      ? apptDate.getFullYear() + "-" + String(apptDate.getMonth()+1).padStart(2,"0") + "-" + String(apptDate.getDate()).padStart(2,"0")
      : apptTime.slice(0,10);
    const svc = normalizeService(svcRaw) || svcRaw || "Other";

    // Resolve appointment status — Appointment Status column is authoritative
    const apptStatus = String(r["Appointment Status"] || r["Status"] || r["status"] || "").toLowerCase().trim();
    let statusKey = null;
    if      (apptStatus.includes("complet"))                                                          statusKey = "completed";
    else if (apptStatus.includes("no show") || apptStatus.includes("noshow") || apptStatus.includes("no-show")) statusKey = "no show";
    else if (apptStatus.includes("cancel"))                                                           statusKey = "cancelled";
    else if (apptStatus.includes("schedul") || apptStatus.includes("created"))                       statusKey = "scheduled";

    // Pre-aggregated manual entry rows (no Appointment Time, raw counts) — bypass dedup
    const preComp   = parseInt(r["completed"]||0);
    const preNoShow = parseInt(r["no_show"]||r["no show"]||0);
    const preCancel = parseInt(r["cancelled"]||r["canceled"]||0);
    const isPreAgg  = !r["Appointment Time"] && (preComp > 0 || preNoShow > 0 || preCancel > 0);

    if (isPreAgg) {
      if (!by[csm]) by[csm] = {};
      if (!by[csm][dayKey]) by[csm][dayKey] = {};
      if (!by[csm][dayKey][svc]) by[csm][dayKey][svc] = {completed:0, noShow:0, cancelled:0, scheduled:0};
      by[csm][dayKey][svc].completed += preComp;
      by[csm][dayKey][svc].noShow    += preNoShow;
      by[csm][dayKey][svc].cancelled += preCancel;
      return;
    }

    if (!statusKey) return; // unknown status: skip

    if (isNaN(apptDate)) return;
    entries.push({csm, dayKey, svc, svcRaw, email: emailRaw, time: apptDate.getTime(), statusKey, priority: CALL_STATUS_PRIORITY[statusKey] || 0});
  });

  // ── Pass 2: apply the booking rules above, then aggregate into by[csm][day][svc] ──
  resolveCallBookings(entries).forEach(({csm, dayKey, svc, statusKey}) => {
    if (!by[csm]) by[csm] = {};
    if (!by[csm][dayKey]) by[csm][dayKey] = {};
    if (!by[csm][dayKey][svc]) by[csm][dayKey][svc] = {completed:0, noShow:0, cancelled:0, scheduled:0};
    if      (statusKey === "completed")  by[csm][dayKey][svc].completed++;
    else if (statusKey === "no show")    by[csm][dayKey][svc].noShow++;
    else if (statusKey === "cancelled")  by[csm][dayKey][svc].cancelled++;
    else if (statusKey === "scheduled")  by[csm][dayKey][svc].scheduled++;
  });

  console.log("[mapCalls] parsed", Object.keys(by).length, "CSMs,",
    by && Object.keys(by).length, "CSMs with call data");
  return by;
}

function getCallWeeks(callData) {
  // Returns sorted unique day keys (YYYY-MM-DD)
  const weeks = new Set();
  Object.values(callData).forEach(csmData =>
    Object.keys(csmData).forEach(w => weeks.add(w))
  );
  return [...weeks].sort();
}

function getCallTotals(callData, csmName, week) {
  const wData = (callData[csmName]||{})[week] || {};
  const totals = {completed:0, noShow:0, cancelled:0, total:0, byService:{}};
  Object.entries(wData).forEach(([svc, d]) => {
    totals.completed += d.completed;
    totals.noShow    += d.noShow;
    totals.cancelled += (d.cancelled||0);
    const svcTotal = d.completed+d.noShow+(d.cancelled||0);
    totals.byService[svc] = {...d, cancelled:d.cancelled||0, total: svcTotal,
      rate: d.completed+d.noShow > 0 ? d.noShow/(d.completed+d.noShow) : 0};
  });
  totals.total = totals.completed + totals.noShow + totals.cancelled;
  totals.rate  = totals.completed+totals.noShow > 0 ? totals.noShow/(totals.completed+totals.noShow) : 0;
  return totals;
}

function mapBobAdj(rows) {
  // New "bob_adjustments" tab is a form-submission log. Columns include:
  // CSM Name - First Name, CSM Name - Last Name, Account Name, Enterprise ID,
  // Which assets?, MRR Amount removal or increase, Decision, Correct CSM Name - First/Last Name, etc.
  // Per team direction: apply all rows regardless of Decision status, ignore
  // "Correct CSM Name" reassignment fields for now, and treat every adjustment as a positive
  // credit added to the CSM's ending book (current MRR / retention) — regardless of the sign
  // entered on the submission form — since these corrections represent revenue that shouldn't
  // count against the CSM's retention (e.g. moved to another team), not a further loss.
  const pf = v => { const x=parseFloat(String(v||"").replace(/[$,]/g,"")); return isNaN(x)?0:x; };
  const adj = {}; // {csmName: {lcmDelta, entries:[{e,a,l,n}]}}
  rows.forEach(r => {
    const first = (r["CSM Name - First Name"]||"").trim();
    const last  = (r["CSM Name - Last Name"]||"").trim();
    const csmRaw = (first && last) ? (first+" "+last) : (r["CSM Name"]||"").trim(); // fallback to old single-column format
    const csm = norm(csmRaw)||csmRaw;
    if (!csm||csm.length<3) return;
    const amount = Math.abs(pf(r["MRR Amount removal or increase"]||0)); // always positive credit
    if (amount===0) return;
    const entry = {
      e: (r["Enterprise ID"]||r["Thryv ID"]||"").trim(),
      a: (r["Account Name"]||"").trim(),
      l: (r["Which assets?"]||"").trim(),
      n: amount,
    };
    if (!adj[csm]) adj[csm] = {lcmDelta:0, entries:[]};
    adj[csm].lcmDelta += amount;
    adj[csm].entries.push(entry);
  });
  return adj;
}

function mapBobDet(rows) {
  // Columns: A=CSM Name, B=Enterprise ID, C=Account Name, D=L2, E=Beginning of Quarter, F=End of Quarter, G=Retention%
  // Note: there is no separate "Net Billing" column — net change is computed as End - Beginning.
  const pf = v => { const x=parseFloat(String(v||0).replace(/[$,%]/g,"")); return isNaN(x)?0:x; };
  const lf = raw => {
    if (!raw) return "";
    const s = String(raw).trim();
    if (!s||/TOTAL|GRAND/i.test(s)) return "";
    if (s.includes(",")) { const [last,first]=s.split(",",2); return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim(); }
    return s;
  };
  const det = {};
  // Track canceled accounts per CSM: {acctName: [product, ...]}
  const canceled = {};
  rows.forEach(r => {
    const csmRaw = String(r["CSM Name"]||"").trim();
    if (!csmRaw||/TOTAL|GRAND/i.test(csmRaw)) return;
    const csm = norm(lf(csmRaw))||lf(csmRaw);
    if (!csm||csm.length<3) return;
    const boq = pf(r["Beginning of Quarter"]||0);
    const lcm = pf(r["End of Quarter"]||r["Last Completed Month"]||0);
    const net = lcm - boq;
    const acct = String(r["Account Name"]||"").trim();
    const prod = String(r["L2"]||"").trim();
    const eid  = String(r["Enterprise ID"]||"").trim();

    // Track fully canceled lines (BOQ > 0, End of Quarter = 0)
    if (boq > 0 && lcm === 0 && acct) {
      if (!canceled[csm]) canceled[csm] = {};
      if (!canceled[csm][acct]) canceled[csm][acct] = {eid, products:[]};
      if (prod && !canceled[csm][acct].products.includes(prod))
        canceled[csm][acct].products.push(prod);
    }

    if (net===0) {
      // Still record unchanged line items in the full account list
      if (!det[csm]) det[csm] = {i:[],d:[],all:[]};
      if (!det[csm].all) det[csm].all = [];
      if (acct) det[csm].all.push({ e:eid, a:acct, l:prod, b:boq, m:lcm, n:0, status:"unchanged" });
      return;
    }
    const entry = {
      e: eid, a: acct, l: prod,
      b: boq, m: lcm, n: net,
    };
    if (!det[csm]) det[csm] = {i:[],d:[],all:[]};
    if (!det[csm].all) det[csm].all = [];
    let status;
    if (boq === 0 && lcm > 0) status = "net_new";
    else if (boq > 0 && lcm === 0) status = "cancelled";
    else if (net > 0) status = "increase";
    else status = "decrease";
    if (acct) det[csm].all.push({...entry, status});
    if (net>0) det[csm].i.push(entry);
    else det[csm].d.push(entry);
  });

  // Attach canceled summary to each CSM's det entry
  Object.entries(canceled).forEach(([csm, accts]) => {
    if (!det[csm]) det[csm] = {i:[],d:[],all:[]};
    det[csm].churned = Object.entries(accts).map(([name, v]) => ({
      name, eid: v.eid, products: v.products
    }));
  });

  return det;
}

function mapBob(rows) {
  const bob = {}, coachTotals = {}; let grand = null;
  const pf = v => { const x=parseFloat(String(v||0).replace(/[$,%]/g,"")); return isNaN(x)?0:x; };
  const lf = raw => {
    if (!raw) return "";
    const s = String(raw).trim();
    if (!s || /TOTAL|GRAND/i.test(s)) return "";
    if (s.includes(",")) { const [last,first]=s.split(",",2); return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim(); }
    return s;
  };
  rows.forEach(r => {
    const csmRaw  = String(r["CSM Name"]||r["csm_name"]||r["CSM"]||"").trim();
    const coachRaw= r["CSM Coach"]||r["Coach"]||"";
    const boq=pf(r["Beginning of Quarter"]||r["Beginning Revenue"]||r["BOQ"]||r["boq"]||0);
    const lcm=pf(r["Last Completed Month"]||r["Ending Revenue"]||r["lcm"]||r["Current"]||0);
    const net=pf(r["Net Billing"]||r["net"]||0);
    const pctRaw=pf(r["Retention %"]||r["Retention"]||r["ret"]||r["pct"]||0);
    const pct=pctRaw>1?pctRaw/100:pctRaw;
    if (!csmRaw) return;
    if (/GRAND/i.test(csmRaw)) { grand={boq,lcm,net,pct}; return; }
    if (/TOTAL/i.test(csmRaw)) {
      const cn=lf(csmRaw.replace(/total/gi,"").replace(/,\s*$/,"").trim());
      if (cn) coachTotals[cn]={boq,lcm,net,pct:boq>0?lcm/boq:pct}; return;
    }
    const csm=norm(lf(csmRaw))||lf(csmRaw);
    if (!csm||csm.length<3) return;
    bob[csm]={coach:lf(String(coachRaw)),boq,lcm,net,ret:pct};
  });
  return {bob, coachTotals, grand};
}

function mapSkipped(rows) {
  const FOURTH_RESCHEDULE = "continued after 4th reschedule";
  const by = {};

  if (rows.length > 0) {
    console.log("[mapSkipped] headers:", Object.keys(rows[0]));
    console.log("[mapSkipped] total rows:", rows.length);
    console.log("[mapSkipped] first 3 rows (raw):", rows.slice(0,3));
    const outcomes = [...new Set(rows.map(r=>(r["Outcome"]||"").trim()).filter(Boolean))];
    console.log("[mapSkipped] unique outcomes:", outcomes);
  } else {
    console.log("[mapSkipped] ⚠️ No rows received");
  }

  rows.forEach(r => {
    // This tab contains ALL skipped cadences — capture all rows with a CSM name
    const raw = r["Touchpoint: Owner Name"]||r["Touchpoint: Owner Name \u2191"]||r["Owner Name"]||"";
    const name = norm(raw.trim());
    if (!name || (!isValidCSM(raw.trim()) && !isValidCSM(name))) return;

    const outcome = (r["Outcome"]||"").trim();
    const note    = (r["Notes"]||"").trim();
    const acct    = (r["Account"]||"").trim();
    const is4th   = outcome.toLowerCase().includes("4th") ||
                    outcome.toLowerCase() === FOURTH_RESCHEDULE;

    if (!by[name]) by[name] = {name, count:0, fourthCount:0, accounts:[]};
    by[name].count++;
    if (is4th) by[name].fourthCount++;

    if (acct && !by[name].accounts.find(a=>a.n===acct)) {
      by[name].accounts.push({
        n:    acct,
        note: note||"",
        outcome: outcome||"",
        is4th: is4th,
      });
    }
  });

  console.log("[mapSkipped] results:", Object.keys(by).length, "CSMs:", Object.keys(by));
  return Object.values(by);
}

// ── BUILD UNIFIED CSM LIST ─────────────────────────────────────────────────
function buildCSMs(rev, email, cad, due, ontime, skipped, bobRaw, mcChurn, bcChurn, liveBobDetArg={}, bobAdjArg={}) {
  const m = {};
  const get = name => {
    if (!m[name]) {
      const i = lk(name);
      m[name] = {name, team:(i&&i.t)||"", coach:(i&&i.c)||"", tier:(i&&i.r)||"", region:(i&&i.reg)||"",
        rev:0, mrr:0, ints:0, accts:[],
        sent:0, openRate:0, replyRate:0,
        cadCount:0, cadPct:0,
        dueCount:0, overdueCount:0, newToday:0,
        otTotal:0, otOnTime:0, otPct:null,
        skippedCount:0, skippedFourthCount:0, skippedAccts:[], liveAccounts:{}, churnedAccts:[],
        bobBoq:0, bobLcm:0, bobNet:0, bobRet:null, bobMcc:0, bobMch:[], bobBcc:0, bobBch:[]};
    }
    return m[name];
  };
  // Seed with every active ROSTER member so CSMs with no live data still appear
  Object.entries(ROSTER).forEach(([key, info]) => {
    if (info && info.c && info.t && isValidCSM(key)) {
      const canonical = norm(key) || key;
      if (canonical && !m[canonical]) get(canonical);
    }
  });
  (rev||[]).forEach(d => {
    const c = get(d.name);
    if (!c.team && d.team) c.team = d.team.trim();
    if (!c.coach) { const i=lk(d.name); if(i) c.coach=i.c; }
    c.rev += d.total; c.mrr += d.mrr;
    if (d.total>0||d.nonrev>0) c.ints++;
    c.accts = c.accts.concat(d.accts||[]);
  });
  (email||[]).forEach(d => {
    const c = get(d.name);
    c.sent=d.sent; c.openRate=d.openRate; c.replyRate=d.replyRate;
  });
  (cad||[]).forEach(d => {
    const c = get(d.name);
    c.cadCount=d.total; c.cadPct=d.pct;
  });
  (due||[]).forEach(d => {
    const c = get(d.name);
    c.dueCount=d.due; c.overdueCount=d.overdue; c.newToday=d.newToday; c.liveAccounts=d.accounts||{};
  });
  (ontime||[]).forEach(d => {
    const c = get(d.name);
    c.otTotal=d.total; c.otOnTime=d.onTime; c.otPct=d.pct;
  });
  (skipped||[]).forEach(d => {
    const c = get(d.name);
    c.skippedCount = d.count;
    c.skippedFourthCount = d.fourthCount||0;
    c.skippedAccts = d.accounts||[];
  });
  // Merge BOB billing data from live sheet
  if (bobRaw&&bobRaw.bob) {
    Object.entries(bobRaw.bob).forEach(([rawName, d]) => {
      const name = norm(rawName)||rawName;
      // Try exact match first, then normed name
      const c = m[name] || m[rawName];
      if (c) {
        // Apply bobAdj (same adjustment the BOB tab uses) so retention matches
        const adjKey = bobAdjArg ? Object.keys(bobAdjArg).find(k=>norm(k)===name||k===name) : null;
        const lcmDelta = adjKey ? (bobAdjArg[adjKey].lcmDelta||0) : 0;
        const adjLcm = (d.lcm||0) + lcmDelta;
        c.bobBoq=d.boq||0; c.bobLcm=adjLcm; c.bobNet=(d.net||0)+lcmDelta;
        c.bobRet=(d.boq>0&&adjLcm!=null)?adjLcm/d.boq:(d.ret||null);
      }
    });
  }
  // Merge MC churn
  if (mcChurn) {
    Object.entries(mcChurn).forEach(([rawName, d]) => {
      const name = norm(rawName)||rawName;
      const c = m[name] || m[rawName];
      if (c) { c.bobMcc=d.canceled||0; c.bobMch=d.accts||[]; }
    });
  }
  // Merge BC churn
  if (bcChurn) {
    Object.entries(bcChurn).forEach(([rawName, d]) => {
      const name = norm(rawName)||rawName;
      const c = m[name] || m[rawName];
      if (c) { c.bobBcc=d.canceled||0; c.bobBch=d.accts||[]; }
    });
  }
  // Derive churn from liveBobDet (BOB detail sheet) — account name + products
  if (liveBobDetArg && Object.keys(liveBobDetArg).length > 0) {
    Object.entries(liveBobDetArg).forEach(([rawName, det]) => {
      if (!det.churned || det.churned.length === 0) return;
      const name = norm(rawName) || rawName;
      const c = m[name] || m[rawName];
      if (!c) return;
      // Store churned accounts with products from BOB detail
      c.churnedAccts = det.churned; // [{name, eid, products:[]}]
      c.bobMcc = det.churned.length; // total unique accounts canceled
      c.bobMch = det.churned.map(a => a.name);
    });
  }

  // No hardcoded BOB_CSMS fallback — always show live data or nothing.
  // Showing stale numbers is worse than showing "--".
  return Object.values(m);
}

// ── PARSE HISTORY TAB ─────────────────────────────────────────────────────
function mapHistory(rows) {
  if (!rows || rows.length === 0) { console.log("[mapHistory] no rows"); return []; }
  console.log("[mapHistory] total rows:", rows.length, "first keys:", Object.keys(rows[0]));

  const pf = v => { const x = parseFloat(v); return isNaN(x) ? null : x; };
  const pf0 = v => parseFloat(v) || 0;

  // Check if first row has named headers (e.g. snapshot_date, csm_name)
  const firstKeys = Object.keys(rows[0]);
  const hasHeaders = firstKeys.some(k =>
    k === "snapshot_date" || k === "csm_name" || k === "week_label"
  );

  // Exact column mapping from Apps Script (23 cols as of v3):
  // 0:snapshot_date 1:week_label 2:csm_name 3:coach 4:team
  // 5:revenue 6:mrr 7:otr 8:non_rev_ints
  // 9:emails_sent 10:open_rate 11:reply_rate
  // 12:cadence_pct 13:cadence_total
  // 14:overdue_count 15:due_count
  // 16:ontime_pct 17:ontime_total 18:ontime_count
  // 19:skipped_count
  // 20:bob_boq 21:bob_lcm 22:bob_ret  (NEW in v3 — may be blank in older rows)
  const parseRow = (r, byName) => {
    const date = String(byName ? r["snapshot_date"] : r[0] || "").trim();
    const name = String(byName ? r["csm_name"]      : r[2] || "").trim();
    if (!date || !name) return null;
    if (date === "snapshot_date" || name === "csm_name") return null;
    if (!/^\d{4}-\d{2}-\d{2}/.test(date)) return null;
    const g = (key, idx) => byName ? r[key] : r[idx];
    return {
      date,
      week:         String(g("week_label",   1) || "").trim(),
      name:         norm(name) || name,
      coach:        String(g("coach",        3) || ""),
      team:         String(g("team",         4) || ""),
      rev:          pf0(g("revenue",        5)),
      mrr:          pf0(g("mrr",            6)),
      sent:         pf0(g("emails_sent",    9)),
      openRate:     pf(g("open_rate",       10)),
      replyRate:    pf(g("reply_rate",      11)),
      cadPct:       pf(g("cadence_pct",     12)),
      cadTotal:     pf0(g("cadence_total",  13)),
      overdueCount: pf0(g("overdue_count",  14)),
      dueCount:     pf0(g("due_count",      15)),
      otPct:        pf(g("ontime_pct",      16)),
      otTotal:      pf0(g("ontime_total",   17)),
      otOnTime:     pf0(g("ontime_count",   18)),
      skipped:      pf0(g("skipped_count",  19)),
      bobBoq:       pf(g("bob_boq",          20)),
      bobLcm:       pf(g("bob_lcm",          21)),
      bobRet:       pf(g("bob_ret",          22)),
    };
  };

  if (hasHeaders) {
    return rows.map(r => parseRow(r, true)).filter(Boolean);
  }

  // Positional fallback (no header row)
  return rows.map(r => parseRow(Object.values(r), false)).filter(Boolean);
}


// ── Q3 BOB current rollup mapper ────────────────────────────────────────────
function mapQ3Current(rows) {
  if (!rows || rows.length === 0) return {};
  const headers = rows[0] ? Object.keys(rows[0]) : [];
  const g = (row, h) => { const k = Object.keys(row).find(x=>x.toLowerCase().replace(/ /g,"_")===h.toLowerCase()); return k ? row[k] : ""; };
  const pf = v => parseFloat(String(v||"").replace(/[$,%]/g,""))||0;
  return Object.fromEntries(
    rows.filter(r=>{
      const n = g(r,"csm_name");
      if (!n) return false;
      if (n.toUpperCase().includes(" TOTAL")) return false; // skip subtotal rows
      return true;
    }).map(r => {
      const rawName = g(r,"csm_name");
      // Use the name as-is from the results tab (already canonical from Apps Script)
      // norm() lowercases which breaks map lookups — store under original casing
      const name = rawName;
      return [name, {
        name,
        boqOriginal:  pf(g(r,"boq_original")),
        boqAdjusted:  pf(g(r,"boq_adjusted")),
        currentMrr:   pf(g(r,"current_mrr")),
        netNewMrr:    pf(g(r,"net_new_mrr")),
        removedMrr:   pf(g(r,"removed_mrr")),
        cancelledMrr: pf(g(r,"cancelled_mrr")),
        retPct:       pf(g(r,"retention_pct")),
        netNewCount:  parseInt(g(r,"net_new_count"))||0,
        removedCount: parseInt(g(r,"removed_count"))||0,
        cancelledCount: parseInt(g(r,"cancelled_count"))||0,
        runDate:      g(r,"run_date"),
      }];
    })
  );
}

// ── Q3 BOB log mapper ────────────────────────────────────────────────────────
function mapQ3Log(rows) {
  if (!rows || rows.length === 0) return [];
  const g = (row, h) => { const k = Object.keys(row).find(x=>x.toLowerCase().replace(/ /g,"_")===h.toLowerCase()); return k ? row[k] : ""; };
  const pf = v => parseFloat(String(v||"").replace(/[$,%]/g,""))||0;
  return rows.filter(r=>g(r,"csm_name")).map(r => ({
    date:       g(r,"log_date"),
    csm:        norm(g(r,"csm_name")) || g(r,"csm_name"),
    acct:       g(r,"account_name"),
    eid:        g(r,"enterprise_id"),
    event:      g(r,"event_type"),
    mrrBefore:  pf(g(r,"mrr_before")),
    mrrAfter:   pf(g(r,"mrr_after")),
    mrrDelta:   pf(g(r,"mrr_delta")),
    note:       g(r,"note"),
  }));
}

// Build per-CSM weekly trend: {csmName: [{week, date, rev, openRate, cadPct, otPct, overdue}]}
function buildTrends(historyRows) {
  const by = {};
  historyRows.forEach(r => {
    if (!by[r.name]) by[r.name] = [];
    by[r.name].push(r);
  });
  // Sort each CSM's history by date ascending
  Object.keys(by).forEach(name => {
    by[name].sort((a, b) => a.date.localeCompare(b.date));
  });
  return by;
}

// Get unique weeks across all history, sorted ascending
function getWeeks(historyRows) {
  const seen = {};
  historyRows.forEach(r => { seen[r.week] = r.date; });
  return Object.entries(seen).sort((a, b) => a[1].localeCompare(b[1])).map(([w]) => w);
}

// ── TREND ARROW ────────────────────────────────────────────────────────────
function TrendArrow({curr, prev, isPercent, higherBetter=true}) {
  if (curr == null || prev == null) return null;
  const delta = curr - prev;
  if (Math.abs(delta) < 0.005) return <span style={{color:"#808080",fontSize:12,marginLeft:3}}>→</span>;
  const up = delta > 0;
  const good = higherBetter ? up : !up;
  const col = good ? "#16a34a" : "#dc2626";
  const arrow = up ? "↑" : "↓";
  const label = isPercent ? Math.round(Math.abs(delta)*100)+"pp" : Math.round(Math.abs(delta));
  return <span style={{color:col,fontSize:12,marginLeft:3,fontWeight:500}}>{arrow}{label}</span>;
}

// ── SPARKLINE ──────────────────────────────────────────────────────────────
function Sparkline({values, color="#FF5000", height=24, width=80}) {
  const valid = values.filter(v => v != null);
  if (valid.length < 2) return <span style={{color:"#ccc",fontSize:12}}>—</span>;
  const min = Math.min(...valid), max = Math.max(...valid);
  const range = max - min || 1;
  const pts = values.map((v, i) => {
    const x = (i / (values.length - 1)) * width;
    const y = v != null ? height - ((v - min) / range) * (height - 4) - 2 : null;
    return {x, y};
  }).filter(p => p.y != null);
  if (pts.length < 2) return null;
  const d = pts.map((p, i) => (i === 0 ? "M" : "L") + p.x.toFixed(1) + "," + p.y.toFixed(1)).join(" ");
  return (
    <svg width={width} height={height} style={{display:"inline-block",verticalAlign:"middle"}}>
      <path d={d} fill="none" stroke={color} strokeWidth={1.5} strokeLinecap="round" strokeLinejoin="round"/>
      <circle cx={pts[pts.length-1].x} cy={pts[pts.length-1].y} r={2.5} fill={color}/>
    </svg>
  );
}

// ── STYLES ─────────────────────────────────────────────────────────────────
const S = {
  card: {background:"#fff",border:"0.5px solid rgba(41,53,93,.09)",borderRadius:12,padding:16},
  nav:  {background:"#29355D"},
};

// ── BAR COMPONENT ──────────────────────────────────────────────────────────
function Bar({label,val,hi,lo}) {
  const p = val!=null ? Math.min(val*100,100) : 0;
  const col = val!=null ? bc(val,hi,lo) : "#e5e7eb";
  return (
    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
      <span style={{width:65,flexShrink:0,fontSize:12,fontWeight:500,color:"#808080",textTransform:"uppercase"}}>{label}</span>
      <div style={{flex:1,height:5,background:"#ECEEF1",borderRadius:3,overflow:"hidden"}}>
        <div style={{width:p.toFixed(1)+"%",height:"100%",background:col,borderRadius:3}}/>
      </div>
      <span style={{width:30,textAlign:"right",fontSize:13,fontWeight:500,color:col,flexShrink:0}}>
        {val!=null ? Math.round(val*100)+"%" : "--"}
      </span>
    </div>
  );
}

// ── COACH CARD ─────────────────────────────────────────────────────────────
function CoachCard({coach, csms, onSelectCSM, onSelectCoach}) {
  const [expanded, setExpanded] = useState(false);
  const PREVIEW = 7;
  const team = csms.filter(c => (lk(c.name)&&lk(c.name).c===coach.e)||c.coach===coach.e);
  const cadC = team.filter(c=>c.cadCount>0);
  const emC  = team.filter(c=>c.sent>0);
  const otC  = team.filter(c=>c.otTotal>=3);
  const avgCad  = cadC.length ? cadC.reduce((s,c)=>s+c.cadPct,0)/cadC.length : null;
  const avgOpen = emC.length  ? emC.reduce((s,c)=>s+c.openRate,0)/emC.length : null;
  const avgOT   = otC.length  ? otC.reduce((s,c)=>s+c.otPct,0)/otC.length : null;
  const revPct  = team.length ? team.filter(c=>c.rev>0||c.ints>0).length/team.length : null;
  const teamRev = team.reduce((s,c)=>s+c.rev,0);
  const bobC  = team.filter(c=>c.bobRet!=null);
  const avgBob = bobC.length ? bobC.reduce((s,c)=>s+c.bobRet,0)/bobC.length : null;
  let sc=0,sf=0;
  if(cadC.length>0&&avgCad!=null){sc+=Math.min(avgCad/0.9,1)*25;sf++;}
  if(avgOpen!=null){sc+=Math.min(avgOpen/0.7,1)*20;sf++;}
  if(avgOT!=null){sc+=Math.min(avgOT/0.8,1)*15;sf++;}
  if(revPct!=null){sc+=Math.min(revPct/0.7,1)*20;sf++;}
  if(avgBob!=null){sc+=Math.min(avgBob/0.91,1)*20;sf++;}
  // Skipped cadence penalty: -5 pts per CSM with skips, capped at -25
  const skippedOnTeam = team.filter(c=>c.skippedCount>0).length;
  if(sf>0 && skippedOnTeam>0) sc = Math.max(0, sc - Math.min(skippedOnTeam*5, 25));
  const score = sf ? Math.round(Math.min(sc,100)) : null;
  const cls = score==null?"none":score>=75?"win":score>=50?"warn":"att";
  const sCol = {win:"#16a34a",warn:"#d97706",att:"#dc2626",none:"#888"}[cls];
  const topCol = {win:"#16a34a",warn:"#d97706",att:"#dc2626",none:"#e5e7eb"}[cls];
  const wins=cadC.filter(c=>c.cadPct>=0.9).length;
  const warns=cadC.filter(c=>c.cadPct>=0.5&&c.cadPct<0.9).length;
  const atts=cadC.filter(c=>c.cadPct>0&&c.cadPct<0.9).length;

  // Sort: on-time % desc (if available), then cadence % desc, then alphabetical
  const sorted = [...team].sort((a,b) => {
    const aOT = a.otTotal>=3 ? a.otPct : null;
    const bOT = b.otTotal>=3 ? b.otPct : null;
    if (aOT!==null && bOT!==null && aOT!==bOT) return bOT-aOT;
    if (aOT!==null && bOT===null) return -1;
    if (aOT===null && bOT!==null) return 1;
    if ((b.cadPct||0) !== (a.cadPct||0)) return (b.cadPct||0)-(a.cadPct||0);
    return a.name.localeCompare(b.name);
  });

  const visible = expanded ? sorted : sorted.slice(0, PREVIEW);
  const hiddenCount = sorted.length - PREVIEW;

  return (
    <div style={{...S.card,position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",top:0,left:0,right:0,height:3,background:topCol}}/>
      <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",gap:8}}>
        <div style={{flex:1,minWidth:0}}>
          <div style={{fontSize:13,fontWeight:500,color:"#29355D",marginTop:4,cursor:"pointer"}} onClick={()=>onSelectCoach(coach.e)}>
            {coach.n}
          </div>
          <div style={{fontSize:13,fontWeight:500,color:coach.col,marginBottom:6}}>{coach.t}</div>
          <div style={{fontSize:13,color:"#808080",marginBottom:8}}>Revenue: <strong style={{color:"#FF5000"}}>{fk(teamRev)}</strong></div>
        </div>
        {TEAM_LOGOS[coach.t]&&<img src={TEAM_LOGOS[coach.t]} alt={coach.t}
          style={{width:72,height:72,objectFit:"contain",borderRadius:8,flexShrink:0,marginTop:2,
            background:coach.t==="White Wave Warriors"?"#1a1a1a":coach.t==="Analytics Anonymous"||coach.t==="The Dominican Dream Team"?"#fff":"transparent",
            padding:coach.t==="White Wave Warriors"||coach.t==="Analytics Anonymous"||coach.t==="The Dominican Dream Team"?4:0}}/>}
      </div>
      <div style={{display:"flex",alignItems:"baseline",gap:6,marginBottom:8}}>
        <span style={{fontSize:40,fontWeight:500,lineHeight:1,color:sCol}}>{score!=null?score:"--"}</span>
        <div style={{fontSize:13,color:"#808080",lineHeight:1.4}}>/ 100<br/><span style={{fontSize:12}}>{wins}✓ {warns}⚠ {atts}✗</span></div>
      </div>
      <Bar label="Cadence"   val={avgCad}  hi={0.9} lo={0.5}/>
      <Bar label="On-time"   val={avgOT}   hi={0.8} lo={0.6}/>
      <Bar label="Email"     val={avgOpen} hi={0.7} lo={0.35}/>
      <Bar label="Revenue"   val={revPct}  hi={0.7} lo={0.4}/>
      <Bar label="Retention" val={avgBob}  hi={0.91} lo={0.85}/>
      <div style={{height:.5,background:"rgba(41,53,93,.07)",margin:"10px 0"}}/>
      <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>CSM Status</div>
      {visible.map(c => {
        const hc = c.cadCount>0;
        const bdgTxt = hc?(c.cadPct>=0.9?"Win":c.cadPct>=0.5?"Watch":"Coach"):"No tasks";
        const bdgCol = hc?(c.cadPct>=0.9?"rgba(22,163,74,.12)":c.cadPct>=0.5?"rgba(217,119,6,.12)":"rgba(220,38,38,.12)"):"rgba(128,128,128,.1)";
        const bdgFg  = hc?(c.cadPct>=0.9?"#166534":c.cadPct>=0.5?"#854d0e":"#991b1b"):"#808080";
        return (
          <div key={c.name} style={{display:"flex",alignItems:"center",gap:6,padding:"3px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",cursor:"pointer"}} onClick={()=>onSelectCSM(c.name)}>
            <span style={{flex:1,fontSize:13,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",color:"#121212"}}>{dispName(c.name)}</span>
            <span style={{fontSize:13,fontWeight:500,width:28,textAlign:"right",flexShrink:0,color:hc?pc(c.cadPct):"#888"}}>{hc?Math.round(c.cadPct*100)+"%":"--"}</span>
            <span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:bdgCol,color:bdgFg,flexShrink:0}}>{bdgTxt}</span>
            {c.overdueCount>0&&<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b",flexShrink:0}}>{c.overdueCount}!</span>}
            {c.skippedCount>0&&<span style={{fontSize:12,fontWeight:700,padding:"1px 7px",borderRadius:20,background:"rgba(139,0,0,.15)",color:"#7f1d1d",flexShrink:0}} title="Continued After 4th Reschedule">🚩{c.skippedCount}</span>}
            {c.otTotal>=3&&<span style={{fontSize:12,color:pc(c.otPct),marginLeft:2,flexShrink:0}}>{Math.round(c.otPct*100)}%⏱</span>}
          </div>
        );
      })}
      {sorted.length > PREVIEW && (
        <button
          onClick={()=>setExpanded(e=>!e)}
          style={{width:"100%",marginTop:8,padding:"5px 0",fontSize:13,fontWeight:500,color:"#FF5000",background:"rgba(255,80,0,.06)",border:"0.5px solid rgba(255,80,0,.2)",borderRadius:6,cursor:"pointer",textAlign:"center"}}>
          {expanded ? "▲ Show less" : `▼ +${hiddenCount} more`}
        </button>
      )}
    </div>
  );
}

// ── CSM DETAIL VIEW ────────────────────────────────────────────────────────
function CSMDetail({csm: csmRaw, onClear, bobRaw, mcChurn, bcChurn, liveBobDet={}, bobAdj={}, isCsmView=false}) {
  const getDet = n => {
    const base = liveBobDet[n]||liveBobDet[norm(n)]||BOB_DETAIL[n]||BOB_DETAIL[norm(n)]||{};
    const adjKey = Object.keys(bobAdj).find(k=>norm(k)===n||k===n);
    if (!adjKey) return base;
    const adj = bobAdj[adjKey];
    const extraInc = adj.entries.filter(e=>e.n>0).map(e=>({...e, b:0, m:e.n, _adj:true}));
    const extraDec = adj.entries.filter(e=>e.n<0).map(e=>({...e, b:0, m:e.n, _adj:true}));
    return {...base, i:[...(base.i||[]),...extraInc], d:[...(base.d||[]),...extraDec]};
  };
  // Merge live BOB data over whatever's in csm object (live sheet > hardcoded)
  const liveBob = (bobRaw&&bobRaw.bob) ? Object.entries(bobRaw.bob).find(([k])=>norm(k)===csmRaw.name||k===csmRaw.name) : null;
  const liveMc  = mcChurn  ? Object.entries(mcChurn).find(([k])=>norm(k)===csmRaw.name||k===csmRaw.name)  : null;
  const liveBc  = bcChurn  ? Object.entries(bcChurn).find(([k])=>norm(k)===csmRaw.name||k===csmRaw.name)  : null;
  const csm = {
    ...csmRaw,
    bobBoq: liveBob ? liveBob[1].boq||0 : csmRaw.bobBoq,
    bobLcm: liveBob ? liveBob[1].lcm||0 : csmRaw.bobLcm,
    bobNet: liveBob ? liveBob[1].net||0 : csmRaw.bobNet,
    bobRet: liveBob ? (liveBob[1].boq>0&&liveBob[1].lcm!=null?liveBob[1].lcm/liveBob[1].boq:liveBob[1].ret) : csmRaw.bobRet,
    bobMcc: liveMc  ? liveMc[1].canceled||0  : csmRaw.bobMcc,
    bobMch: liveMc  ? liveMc[1].accts||[]    : csmRaw.bobMch,
    bobBcc: liveBc  ? liveBc[1].canceled||0  : csmRaw.bobBcc,
    bobBch: liveBc  ? liveBc[1].accts||[]    : csmRaw.bobBch,
    churnedAccts: csmRaw.churnedAccts||[],
  };
  const [cadTab, setCadTab] = useState("due"); // "due" | "ontime"
  const i = lk(csm.name)||{};
  const coach = COACHES.find(c=>c.e===(i.c||csm.coach));
  const ot = csm.otTotal>=1 ? csm : null;
  const totalAcctRev = csm.accts.reduce((s,a)=>s+a.m+a.o,0);
  // Due/overdue comes ONLY from live sheet (gid=341836664) — no hardcoded fallback
  const liveAccts = csm.liveAccounts || {};
  const dueAccts = Object.entries(liveAccts)
    .map(([acctName, tasks]) => ({n: acctName, d: tasks}))
    .filter(a => a.d.length > 0)
    .sort((a,b) => {
      const aOv = a.d.some(t=>t.ov) ? 1 : 0;
      const bOv = b.d.some(t=>t.ov) ? 1 : 0;
      return bOv - aOv || a.n.localeCompare(b.n);
    });

  // On-time history — live from CSV_ONTIME (mapOnTimeByAccount), keyed by
  // canonical CSM name — same source as the org-wide on-time %, just broken
  // out per account here.
  const cadAccts = (onTimeByAccount && onTimeByAccount[csm.name]) || [];
  const otAccts  = cadAccts.filter(a=>a.ott>0);
  const totalDueTasks = dueAccts.reduce((s,a)=>s+a.d.length,0);
  const overdueAccts  = dueAccts.filter(a=>a.d.some(t=>t.ov));

  const wins=[], atts=[];
  if(csm.rev>0) { wins.push("You logged "+fd(csm.rev)+" in revenue this period"+(csm.mrr>0?" ("+fd(csm.mrr)+" MRR)":"")+" — great work!"); }
  else { atts.push("No revenue logged yet this period — look for upsell or upgrade opportunities with your accounts"); }
  if(csm.sent>0) {
    if(csm.openRate>=0.7) wins.push("Your email open rate is "+pp(csm.openRate)+" — above the 70% target, your subject lines are landing");
    else if(csm.openRate>=0.5) atts.push("Your email open rate is "+pp(csm.openRate)+" — try refreshing your subject lines to get above 70%");
    else atts.push("Your email open rate is "+pp(csm.openRate)+" — your cadence emails may need new subject lines or content");
    if(csm.replyRate>0.15) wins.push("Strong reply rate of "+pp(csm.replyRate)+" — your clients are responding and engaging");
  } else { atts.push("No email activity found — make sure your cadence is active and running"); }
  if(ot&&ot.otTotal>=3) {
    if(ot.otPct>=0.8) wins.push("You're completing cadence tasks on time "+pp(ot.otPct)+" of the time across "+ot.otTotal+" tasks — keep it up");
    else if(ot.otPct>=0.6) atts.push("Your on-time cadence rate is "+pp(ot.otPct)+" — aim for 80%+ by catching tasks before they go overdue");
    else atts.push("Your on-time rate is "+pp(ot.otPct)+" across "+ot.otTotal+" tasks — prioritize completing tasks on their scheduled day");
  }
  // BOB retention insights
  if (csm.bobRet!=null) {
    if (csm.bobRet>=0.91) wins.push("Your book retention is "+pp(csm.bobRet)+" — above the 91% goal, you're protecting your book well");
    else if (csm.bobRet>=0.88) atts.push("Your retention is "+pp(csm.bobRet)+", just below the 91% goal — reach out to any at-risk accounts this week");
    else atts.push("Your retention is "+pp(csm.bobRet)+", which is below goal — prioritize proactive conversations with accounts showing low engagement");
  }
  if (csm.churnedAccts&&csm.churnedAccts.length>0) atts.push(csm.churnedAccts.length+" account"+(csm.churnedAccts.length>1?"s have":" has")+" churned this quarter ("+csm.churnedAccts.slice(0,3).map(a=>a.name+(a.products&&a.products.length?" ["+a.products.join(", ")+"]":"")).join(", ")+")");
  else if (csm.bobMcc>0) atts.push(csm.bobMcc+" MC account"+(csm.bobMcc>1?"s":"")+" canceled this quarter — review what happened and document in notes");
  if (csm.bobNet<0&&csm.bobBoq>0) {
    const lostPct = Math.abs(csm.bobNet)/csm.bobBoq;
    if (lostPct>0.1) atts.push("Your book is down "+pp(lostPct)+" ("+fd(Math.abs(csm.bobNet))+") vs. start of quarter — focus on stabilizing remaining at-risk accounts");
  }
  if(csm.skippedCount>0) {
    if (csm.skippedFourthCount>0) {
      atts.unshift("🚩 "+csm.skippedFourthCount+" account"+(csm.skippedFourthCount>1?"s have":" has")+" been rescheduled 4+ times — connect with your coach about next steps");
    }
    const regularSkips = csm.skippedCount - csm.skippedFourthCount;
    if (regularSkips>0) atts.push("You had "+regularSkips+" skipped cadence task"+(regularSkips>1?"s":"")+" yesterday — check the account notes and reschedule");
  }
  else if(csm.overdueCount>0) atts.push("You have "+csm.overdueCount+" overdue task"+(csm.overdueCount>1?"s":"")+" across "+overdueAccts.length+" account"+(overdueAccts.length>1?"s":"")+" — complete these today");
  if(csm.cadCount>0) {
    if(csm.cadPct>=0.9) wins.push("Cadence completion at "+pp(csm.cadPct)+" — you're hitting the 90% target");
    else atts.push("Your cadence completion is "+pp(csm.cadPct)+", below the 90% target — check for overdue tasks in the table below");
  }

  const statBox = (label, val, sub, col) => (
    <div style={{background:"#F4F6FB",borderRadius:8,padding:14}}>
      <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>{label}</div>
      <div style={{fontSize:20,fontWeight:500,color:col||"#29355D",lineHeight:1.2}}>{val}</div>
      {sub&&<div style={{fontSize:13,color:"#808080",marginTop:3}}>{sub}</div>}
    </div>
  );

  const tdS = {padding:"7px 8px 7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontSize:12,verticalAlign:"top"};
  const thS = {fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 8px 8px 0",textAlign:"left",borderBottom:"0.5px solid rgba(41,53,93,.08)"};

  return (
    <div>
      {/* Header card */}
      <div style={{...S.card,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:4}}>
          <div style={{fontSize:20,fontWeight:500,color:"#29355D"}}>
            {isCsmView ? "👋 Your daily snapshot — "+csm.name.split(" ")[0] : csm.name}
          </div>
          {onClear&&<button onClick={onClear} style={{fontSize:13,color:"#FF5000",background:"none",border:"0.5px solid #FF5000",borderRadius:20,padding:"4px 12px",cursor:"pointer"}}>✕ Clear filter</button>}
        </div>
        <div style={{fontSize:12,color:"#808080",marginBottom:16}}>
          {isCsmView
            ? (i.t||csm.team||"")+(i.r?" · "+i.r:"")+(coach?" · Coach: "+coach.n:"")
            : (i.t||csm.team||"")+(i.r?" · "+i.r:"")+(coach?" · Coach: "+coach.n:"")}
        </div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:12}}>
          {statBox("Revenue",       csm.rev>0?fd(csm.rev):"--",       csm.mrr>0?"MRR "+fd(csm.mrr):null,                                          csm.rev>0?"#FF5000":null)}
          {statBox("Email open",    csm.sent>0?pp(csm.openRate):"--",  csm.sent>0?csm.sent+" sent · "+pp(csm.replyRate)+" reply":"No emails",       csm.sent>0?pc(csm.openRate):null)}
          {statBox("Cadence",       csm.cadCount>0?pp(csm.cadPct):csm.overdueCount>0?csm.overdueCount+" overdue":"No tasks", csm.dueCount>0?csm.dueCount+" due · "+csm.newToday+" new":"Nothing due yesterday", csm.cadCount>0?pc(csm.cadPct):csm.overdueCount>0?"#dc2626":null)}
          {statBox("On-time %",     ot&&ot.otTotal>=1?pp(ot.otPct):"--", ot&&ot.otTotal>=1?ot.otOnTime+"/"+ot.otTotal+" on time":"No data",         ot&&ot.otTotal>=1?pc(ot.otPct):null)}
          {statBox("Retention",     csm.bobRet!=null?pp(csm.bobRet):"--", csm.bobBoq>0?"BOQ "+fd(csm.bobBoq):"No BOB data",                        csm.bobRet!=null?(csm.bobRet>=0.91?"#16a34a":csm.bobRet>=0.85?"#d97706":"#dc2626"):null)}
          {statBox("Integrations",  csm.accts.length||"--",             csm.accts.length>0?fd(totalAcctRev)+" total":null,                          null)}
        </div>
      </div>

      {/* Insights */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>
        <div style={{background:"rgba(22,163,74,.06)",border:"0.5px solid rgba(22,163,74,.2)",borderRadius:12,padding:16}}>
          <div style={{fontSize:12,fontWeight:500,color:"#166534",marginBottom:10}}>✓ What's working</div>
          {wins.length===0
            ? <div style={{fontSize:12,color:"#808080",fontStyle:"italic"}}>Keep going — wins will show up here as your data comes in</div>
            : wins.map((w,idx)=><div key={idx} style={{fontSize:12,padding:"5px 0",borderBottom:"0.5px solid rgba(0,0,0,.06)",display:"flex",gap:6}}><span style={{color:"#16a34a",flexShrink:0}}>✓</span>{w}</div>)}
        </div>
        <div style={{background:"rgba(220,38,38,.05)",border:"0.5px solid rgba(220,38,38,.15)",borderRadius:12,padding:16}}>
          <div style={{fontSize:12,fontWeight:500,color:"#991b1b",marginBottom:10}}>⚠ Needs your attention</div>
          {atts.length===0
            ? <div style={{fontSize:12,color:"#808080",fontStyle:"italic"}}>Nothing urgent — you're in good shape today! 🎉</div>
            : atts.map((a,idx)=><div key={idx} style={{fontSize:12,padding:"5px 0",borderBottom:"0.5px solid rgba(0,0,0,.06)",display:"flex",gap:6}}><span style={{color:"#dc2626",flexShrink:0}}>⚠</span>{a}</div>)}
        </div>
      </div>

      {/* Book of business */}
      {csm.bobBoq>0&&<div style={{...S.card,marginBottom:16}}>
        <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Book of business — this quarter</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(4,minmax(0,1fr))",gap:12,marginBottom:csm.bobMcc+csm.bobBcc>0?16:0}}>
          {[
            {l:"Beginning of quarter",v:fd(csm.bobBoq),col:"#29355D"},
            {l:"Current billing",v:fd(csm.bobLcm),col:"#5378FC"},
            {l:"Net change",v:(csm.bobNet<0?"-":"+")+fd(Math.abs(csm.bobNet)),col:csm.bobNet<0?"#dc2626":"#16a34a"},
            {l:"Retention rate",v:pp(csm.bobRet||0),col:csm.bobRet>=0.91?"#16a34a":csm.bobRet>=0.85?"#d97706":"#dc2626"},
          ].map(s=>(
            <div key={s.l} style={{background:"#F4F6FB",borderRadius:8,padding:12}}>
              <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>{s.l}</div>
              <div style={{fontSize:18,fontWeight:500,color:s.col}}>{s.v}</div>
            </div>
          ))}
        </div>
        {/* Churned accounts from BOB detail (preferred) or MC/BC fallback */}
        {(csm.churnedAccts&&csm.churnedAccts.length>0)
          ? <div>
              <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:10}}>
                Churned accounts this quarter ({csm.churnedAccts.length})
              </div>
              {csm.churnedAccts.map((a,i)=>(
                <div key={i} style={{padding:"8px 0",borderBottom:"0.5px solid rgba(41,53,93,.06)",display:"flex",alignItems:"center",justifyContent:"space-between",gap:8}}>
                  <div style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{a.name}</div>
                  <div style={{display:"flex",flexWrap:"wrap",gap:4,justifyContent:"flex-end"}}>
                    {(a.products||[]).map((p,j)=>(
                      <span key={j} style={{fontSize:12,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.08)",color:"#991b1b",fontWeight:500,whiteSpace:"nowrap"}}>{p}</span>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          : (csm.bobMcc>0||csm.bobBcc>0)&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16}}>
              <div>
                <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:8}}>MC churned ({csm.bobMcc})</div>
                {csm.bobMch.map((a,i)=><div key={i} style={{padding:"4px 0",borderBottom:"0.5px solid rgba(41,53,93,.06)",fontSize:12}}>{a}</div>)}
              </div>
              <div>
                <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:8}}>BC churned ({csm.bobBcc})</div>
                {csm.bobBch.map((a,i)=><div key={i} style={{padding:"4px 0",borderBottom:"0.5px solid rgba(41,53,93,.06)",fontSize:12,color:"#991b1b"}}>{a}</div>)}
              </div>
            </div>}
      </div>}

      {/* Skipped cadences detail */}
      {csm.skippedCount>0&&<div style={{...S.card,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
          <span style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>Tasks skipped yesterday — action needed</span>
          <span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:"rgba(127,29,29,.1)",color:"#7f1d1d"}}>{csm.skippedCount} skipped</span>
          {csm.skippedFourthCount>0&&<span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.15)",color:"#991b1b"}}>🚩 {csm.skippedFourthCount} × 4th reschedule</span>}
        </div>
        <div style={{display:"flex",flexDirection:"column",gap:6}}>
          {(csm.skippedAccts||[]).map((a,i)=>{
            const acctInfo = acctNameToAcct[normAcctName(a.n)] || null;
            return (
            <div key={i} style={{borderRadius:8,padding:"8px 12px",
              background:a.is4th?"rgba(127,29,29,.04)":"rgba(217,119,6,.04)",
              border:`0.5px solid ${a.is4th?"rgba(127,29,29,.18)":"rgba(217,119,6,.22)"}`,
              borderLeft:`3px solid ${a.is4th?"#7f1d1d":"#d97706"}`}}>
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:(a.note||acctInfo)?4:0}}>
                <span style={{fontSize:12,fontWeight:500,color:a.is4th?"#7f1d1d":"#92400e"}}>
                  {a.is4th&&"🚩 "}{a.n}
                </span>
                {a.outcome&&<span style={{fontSize:12,padding:"1px 7px",borderRadius:20,
                  background:a.is4th?"rgba(127,29,29,.1)":"rgba(217,119,6,.1)",
                  color:a.is4th?"#7f1d1d":"#92400e"}}>{a.outcome}</span>}
              </div>
              {a.note&&<div style={{fontSize:13,color:"#808080",fontStyle:"italic"}}>"{a.note}"</div>}
              {acctInfo && <div style={{fontSize:11,color:"#808080",marginTop:2}}>
                {acctInfo.eid && <span style={{fontFamily:"monospace"}}>{acctInfo.eid}</span>}
                {acctInfo.eid && " · "}
                {(acctInfo.currency||"$")}{acctInfo.revenue.toLocaleString("en-US",{maximumFractionDigits:0})} current revenue
              </div>}
            </div>
            );
          })}
        </div>
      </div>}

      {/* BOB billing detail — increases / decreases */}
      {(()=>{
        const det = getDet(csm.name)||{};
        const inc = det.i||[], dec = det.d||[];
        if (inc.length===0 && dec.length===0) return null;
        const tdS2={padding:"7px 8px 7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontSize:12,verticalAlign:"top"};
        const thS2={fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 8px 8px 0",textAlign:"left",borderBottom:"0.5px solid rgba(41,53,93,.08)"};
        return <div style={{...S.card,marginBottom:16}}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
            Billing changes this quarter
            {inc.length>0&&<span style={{marginLeft:8,fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(22,163,74,.1)",color:"#166534"}}>↑ {inc.length} increase{inc.length!==1?"s":""}</span>}
            {dec.length>0&&<span style={{marginLeft:6,fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>↓ {dec.length} decrease{dec.length!==1?"s":""}</span>}
          </div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={thS2}>Enterprise ID</th>
              <th style={thS2}>Product</th>
              <th style={{...thS2,textAlign:"right"}}>BOQ</th>
              <th style={{...thS2,textAlign:"right"}}>Current</th>
              <th style={{...thS2,textAlign:"right"}}>Change</th>
              <th style={{...thS2}}>Type</th>
            </tr></thead>
            <tbody>
              {[...inc.map(r=>({...r,_t:"increase"})),...dec.map(r=>({...r,_t:"decrease"}))].sort((a,b)=>b.n-a.n).map((r,i)=>{
                const isInc = r._t==="increase";
                return <tr key={i}>
                  <td style={{...tdS2,fontFamily:"monospace",fontSize:13,color:"#808080"}}>{r.e}</td>
                  <td style={tdS2}>{r.l}</td>
                  <td style={{...tdS2,textAlign:"right",color:"#808080"}}>${r.b.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2})}</td>
                  <td style={{...tdS2,textAlign:"right"}}>${r.m.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2})}</td>
                  <td style={{...tdS2,textAlign:"right",fontWeight:600,color:isInc?"#16a34a":"#dc2626"}}>
                    {isInc?"+":""}{r.n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2})}
                  </td>
                  <td style={tdS2}>
                    <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
                      <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,
                        background:isInc?"rgba(22,163,74,.1)":"rgba(220,38,38,.1)",
                        color:isInc?"#166534":"#991b1b"}}>
                        {isInc?"↑ Increase":"↓ Decrease"}
                      </span>
                      {r._adj&&<span style={{fontSize:12,fontWeight:600,padding:"2px 7px",borderRadius:20,background:"rgba(83,120,252,.1)",color:"#3b5bdb"}}>✦ Adj</span>}
                    </div>
                  </td>
                </tr>;
              })}
            </tbody>
          </table>
        </div>;
      })()}

      {/* Cadence accounts */}
      <div style={{...S.card,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>
            Your tasks
            {dueAccts.length>0&&<span style={{marginLeft:8,fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>{csm.overdueCount} overdue</span>}
          </div>
          <div style={{display:"flex",gap:4,background:"#ECEEF1",borderRadius:8,padding:3}}>
            {[["due","Due / Overdue"],["ontime","On-time history"]].map(([k,l])=>(
              <button key={k} onClick={()=>setCadTab(k)}
                style={{padding:"4px 12px",fontSize:13,fontWeight:500,borderRadius:6,border:"none",background:cadTab===k?"#fff":"transparent",color:cadTab===k?"#29355D":"#808080",cursor:"pointer",boxShadow:cadTab===k?"0 1px 3px rgba(0,0,0,.08)":"none"}}>
                {l}
              </button>
            ))}
          </div>
        </div>

        {cadTab==="due" ? (
          dueAccts.length===0
            ? <div style={{color:"#808080",fontSize:12,padding:"8px 0"}}>You're all caught up — no due or overdue tasks right now 🎉</div>
            : <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr>
                  <th style={{...thS,width:"35%"}}>Account</th>
                  <th style={thS}>Task</th>
                  <th style={{...thS,textAlign:"right"}}>Due date</th>
                  <th style={{...thS,textAlign:"right"}}>Status</th>
                </tr></thead>
                <tbody>
                  {dueAccts
                    .sort((a,b)=>{
                      const aOv=a.d.some(t=>t.ov)?1:0, bOv=b.d.some(t=>t.ov)?1:0;
                      return bOv-aOv || a.n.localeCompare(b.n);
                    })
                    .map(acct=>
                      acct.d.map((task,ti)=>(
                        <tr key={acct.n+ti}>
                          <td style={{...tdS,fontWeight:ti===0?500:400,color:ti===0?"#29355D":"#808080"}}>{ti===0?acct.n:""}</td>
                          <td style={tdS}>{task.t}</td>
                          <td style={{...tdS,textAlign:"right",color:"#808080"}}>{task.due}</td>
                          <td style={{...tdS,textAlign:"right"}}>
                            {task.ov
                              ? <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>Overdue</span>
                              : task.nw
                                ? <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(83,120,252,.1)",color:"#1e3a8a"}}>New today</span>
                                : <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(217,119,6,.1)",color:"#92400e"}}>Due</span>}
                          </td>
                        </tr>
                      ))
                    )}
                </tbody>
              </table>
        ) : (
          otAccts.length===0
            ? <div style={{color:"#808080",fontSize:12,padding:"8px 0"}}>No on-time history for this period</div>
            : <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr>
                  <th style={{...thS,width:"45%"}}>Account</th>
                  <th style={{...thS,textAlign:"right"}}>Tasks</th>
                  <th style={{...thS,textAlign:"right"}}>On-time</th>
                  <th style={{...thS,textAlign:"right"}}>Rate</th>
                </tr></thead>
                <tbody>
                  {otAccts
                    .sort((a,b)=>{
                      const ap=a.ott>0?a.oto/a.ott:0, bp=b.ott>0?b.oto/b.ott:0;
                      return bp-ap || a.n.localeCompare(b.n);
                    })
                    .map(acct=>{
                      const pct = acct.ott>0?acct.oto/acct.ott:0;
                      return <tr key={acct.n}>
                        <td style={{...tdS,fontWeight:500}}>{acct.n}</td>
                        <td style={{...tdS,textAlign:"right",color:"#808080"}}>{acct.ott}</td>
                        <td style={{...tdS,textAlign:"right"}}>{acct.oto}</td>
                        <td style={{...tdS,textAlign:"right",fontWeight:500,color:bc(pct,0.8,0.5)}}>
                          {Math.round(pct*100)}%
                        </td>
                      </tr>;
                    })}
                </tbody>
              </table>
        )}
      </div>

      {/* Revenue integrations */}
      <div style={S.card}>
        <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
          Your revenue submissions — {csm.accts.length} this period{csm.accts.length>0?" · "+fd(totalAcctRev)+" total":""}
        </div>
        {csm.accts.length===0
          ? <div style={{color:"#808080",fontSize:12}}>No revenue submissions yet this period — log your first integration below</div>
          : <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,tableLayout:"fixed"}}>
              <colgroup><col style={{width:"38%"}}/><col style={{width:"10%"}}/><col style={{width:"11%"}}/><col style={{width:"11%"}}/><col style={{width:"30%"}}/></colgroup>
              <thead><tr>{["Business","Type","MRR","OTR","Integration"].map(h=><th key={h} style={{...thS,textAlign:h==="MRR"||h==="OTR"?"right":"left"}}>{h}</th>)}</tr></thead>
              <tbody>{csm.accts.map((a,idx)=>{
                const cls=a.t==="Monthly Recurring Revenue"?"mrr":a.t==="One-Time Revenue"?"otr":"non";
                const sh=a.t==="Monthly Recurring Revenue"?"MRR":a.t==="One-Time Revenue"?"OTR":"Non-Rev";
                const bg=cls==="mrr"?"rgba(22,163,74,.1)":cls==="otr"?"rgba(83,120,252,.1)":"rgba(128,128,128,.1)";
                const fg=cls==="mrr"?"#166534":cls==="otr"?"#1e3a8a":"#808080";
                return <tr key={idx}>
                  <td style={{...tdS,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{a.b}</td>
                  <td style={tdS}><span style={{fontSize:12,fontWeight:500,padding:"2px 7px",borderRadius:20,background:bg,color:fg}}>{sh}</span></td>
                  <td style={{...tdS,textAlign:"right"}}>{a.m>0?fd(a.m):"--"}</td>
                  <td style={{...tdS,textAlign:"right"}}>{a.o>0?fd(a.o):"--"}</td>
                  <td style={{...tdS,color:"#808080",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{a.n||"--"}</td>
                </tr>;
              })}</tbody>
            </table>}
      </div>
    </div>
  );
}

// ── SHARED PERIOD PICKER ─────────────────────────────────────────────────
function PeriodPicker({value, onChange, customFrom, customTo, onFromChange, onToChange, latestDate}) {
  const OPTS = [
    {k:"yesterday",  l:"Yesterday"},
    {k:"last_week",  l:"Last Week"},
    {k:"last_month", l:"Last Month"},
    {k:"last_quarter",l:"Quarter"},
    {k:"ytd",        l:"YTD"},
    {k:"custom",     l:"Custom"},
  ];
  return (
    <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
      <div style={{display:"flex",gap:4,background:"#ECEEF1",borderRadius:8,padding:3}}>
        {OPTS.map(({k,l})=>(
          <button key={k} onClick={()=>onChange(k)}
            style={{padding:"4px 12px",fontSize:13,fontWeight:500,borderRadius:6,border:"none",
              background:value===k?"#fff":"transparent",color:value===k?"#29355D":"#808080",
              cursor:"pointer",boxShadow:value===k?"0 1px 3px rgba(0,0,0,.08)":"none"}}>
            {l}
          </button>
        ))}
      </div>
      {value==="custom"&&(
        <div style={{display:"flex",alignItems:"center",gap:6}}>
          <input type="date" value={customFrom} onChange={e=>onFromChange(e.target.value)}
            style={{fontSize:13,padding:"4px 8px",borderRadius:6,border:"0.5px solid #ddd",color:"#29355D"}}/>
          <span style={{fontSize:13,color:"#808080"}}>–</span>
          <input type="date" value={customTo} onChange={e=>onToChange(e.target.value)}
            style={{fontSize:13,padding:"4px 8px",borderRadius:6,border:"0.5px solid #ddd",color:"#29355D"}}/>
        </div>
      )}
      {latestDate&&<span style={{fontSize:12,color:"#aaa",marginLeft:4}}>as of {latestDate}</span>}
    </div>
  );
}

// ── COACHING TAB ───────────────────────────────────────────────────────────
function CoachingView({csms, coach, onSelectCSM, onSelectCoach, onClear, skippedCSMs, bobRaw, mcChurn, bcChurn, liveBobDet={}, isCsmView=false, bobAdj={}, history=[], callData={}, billingBobByCsm={}, acctNameToAcct={}, onTimeByAccount={}}) {
  const [dateFilter, setDateFilter] = React.useState("last_week");
  const [customFrom, setCustomFrom] = React.useState("");
  const [customTo,   setCustomTo]   = React.useState("");

  if (onSelectCSM._selected) {
    const c = csms.find(x=>x.name===onSelectCSM._selected)||csms[0];
    return c ? <CSMDetail csm={c} onClear={isCsmView?null:onClear} bobRaw={bobRaw} mcChurn={mcChurn} bcChurn={bcChurn} liveBobDet={liveBobDet} bobAdj={bobAdj} isCsmView={isCsmView}/> : null;
  }

  // ── Period range ──────────────────────────────────────────────────────────
  const allHistDates = (history||[]).map(r=>r.date).filter(Boolean).sort();
  const latestKnown  = allHistDates[allHistDates.length-1];
  const latestDate   = latestKnown ? parseLocalDate(latestKnown) : new Date();
  const range = getDateRange(dateFilter, latestDate, customFrom, customTo);
  const inRange = dateStr => {
    if (!range.from || !range.to) return true;
    const d = parseLocalDate(dateStr);
    return d >= range.from && d <= range.to;
  };
  const inScopeNames = new Set(csms.map(c=>c.name));
  const histInRange  = (history||[]).filter(r=>inScopeNames.has(r.name)&&inRange(r.date));

  // ── Per-CSM aggregated stats over the period ──────────────────────────────
  const aggByCsm = {};
  histInRange.forEach(r => {
    if (!aggByCsm[r.name]) aggByCsm[r.name] = {rev:0,sent:0,opens:0,replies:0,cadTotal:0,cadComp:0,otTotal:0,otPct_wsum:0,bobRows:[]};
    const a = aggByCsm[r.name];
    a.rev      += r.rev||0;
    a.sent     += r.sent||0;
    a.opens    += (r.sent||0)*(r.openRate||0);
    a.replies  += (r.sent||0)*(r.replyRate||0);
    a.cadTotal += r.cadTotal||0;
    a.cadComp  += (r.cadTotal||0)*(r.cadPct!=null?r.cadPct:0);
    if (r.otTotal>=1&&r.otPct!=null) { a.otTotal+=r.otTotal; a.otPct_wsum+=r.otTotal*r.otPct; }
    if (r.bobRet!=null) a.bobRows.push({date:r.date,ret:r.bobRet,boq:r.bobBoq});
  });

  // Derive per-CSM period metrics (history-based where available, live fallback for BOB)
  const getPeriodStats = csm => {
    const a = aggByCsm[csm.name]||{};
    const cadPct  = a.cadTotal>0 ? a.cadComp/a.cadTotal : null;
    const otPct   = a.otTotal>0  ? a.otPct_wsum/a.otTotal : null;
    const openRate= a.sent>0 ? Math.min(a.opens/a.sent,1) : null;
    // BOB retention: latest snapshot in period, else live from csm
    let bobRet = csm.bobRet;
    if (a.bobRows&&a.bobRows.length>0) {
      const sorted = a.bobRows.sort((x,y)=>x.date.localeCompare(y.date));
      bobRet = sorted[sorted.length-1].ret;
    }
    return {rev:a.rev||0, cadPct, otPct, openRate, bobRet};
  };

  const coaches = coach ? COACHES.filter(c=>c.e===coach) : COACHES;
  const cols = coaches.length===1?1:coaches.length===2?2:3;
  const overdue = csms.filter(c=>c.overdueCount>0).sort((a,b)=>b.overdueCount-a.overdueCount).slice(0,6);
  const skipped = (skippedCSMs||[]);

  // Attention: flag on period cadence OR live skips/overdue OR live retention
  const attn = csms.filter(c=>{
    const s = getPeriodStats(c);
    const cadBad  = s.cadPct!=null&&s.cadPct<0.9;
    const retBad  = s.bobRet!=null&&s.bobRet<0.91;
    return cadBad||retBad||c.skippedCount>0||(c.overdueCount>0&&s.cadPct==null);
  }).sort((a,b)=>{
    if(b.skippedCount>0&&!a.skippedCount) return 1;
    if(a.skippedCount>0&&!b.skippedCount) return -1;
    const sa=getPeriodStats(a), sb=getPeriodStats(b);
    if(sa.bobRet!=null&&sa.bobRet<0.91&&(sb.bobRet==null||sb.bobRet>=0.91)) return -1;
    if(sb.bobRet!=null&&sb.bobRet<0.91&&(sa.bobRet==null||sa.bobRet>=0.91)) return 1;
    return (sa.cadPct||0)-(sb.cadPct||0);
  });

  const wins = csms.filter(c=>{
    const s = getPeriodStats(c);
    return (s.cadPct==null||s.cadPct>=0.9)&&c.skippedCount===0&&(s.bobRet==null||s.bobRet>=0.91);
  }).sort((a,b)=>{
    const sa=getPeriodStats(a), sb=getPeriodStats(b);
    return (sb.bobRet||0)-(sa.bobRet||0)||(sb.cadPct||0)-(sa.cadPct||0);
  });

  const noHistoryData = histInRange.length===0;

  return (
    <div>
      {/* Period picker */}
      <div style={{marginBottom:16,display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:8}}>
        <div style={{fontSize:13,fontWeight:500,color:"#29355D"}}>Showing data for:</div>
        <PeriodPicker value={dateFilter} onChange={setDateFilter}
          customFrom={customFrom} customTo={customTo}
          onFromChange={setCustomFrom} onToChange={setCustomTo}
          latestDate={latestKnown}/>
      </div>

      {noHistoryData&&dateFilter!=="yesterday"&&(
        <div style={{background:"rgba(217,119,6,.06)",border:"0.5px solid rgba(217,119,6,.25)",borderRadius:10,padding:12,marginBottom:16,fontSize:12,color:"#92400e"}}>
          ⚠ No history data found for this period — showing live cadence signals only. Revenue, email, and on-time % require the history sheet to be populated.
        </div>
      )}

      {/* 🚩 Skipped cadences */}
      {skipped.length>0&&<div style={{background:"rgba(127,29,29,.05)",border:"1px solid rgba(127,29,29,.25)",borderRadius:12,padding:16,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:10}}>
          <span style={{fontSize:16,fontWeight:600,color:"#7f1d1d"}}>🚩 Skipped Cadences — Prior Day</span>
          <span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:"rgba(127,29,29,.12)",color:"#7f1d1d"}}>{skipped.length} CSMs</span>
          {skipped.some(c=>c.skippedFourthCount>0)&&<span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.15)",color:"#991b1b"}}>
            ⚠ {skipped.filter(c=>c.skippedFourthCount>0).length} with 4th reschedule
          </span>}
          <span style={{fontSize:13,color:"#808080",marginLeft:"auto",fontStyle:"italic"}}>Click a name to see details</span>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10}}>
          {skipped.map(c=>{
            const i=lk(c.name)||{};
            const has4th = c.skippedFourthCount>0;
            return <div key={c.name}
              onClick={()=>onSelectCSM(c.name)}
              style={{...S.card,display:"flex",alignItems:"center",gap:10,cursor:"pointer",padding:12,
                borderLeft:`3px solid ${has4th?"#7f1d1d":"#d97706"}`}}>
              <div style={{flex:1,minWidth:0}}>
                <div style={{fontSize:12,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(c.name)}</div>
                <div style={{fontSize:13,color:"#808080",marginTop:2}}>{st(i.t||"")}{has4th?" · 🚩 4th reschedule":""}</div>
              </div>
              <div style={{textAlign:"center",flexShrink:0}}>
                <div style={{fontSize:20,fontWeight:500,color:has4th?"#7f1d1d":"#d97706"}}>{c.skippedCount}</div>
                <div style={{fontSize:12,color:has4th?"#7f1d1d":"#d97706"}}>skipped</div>
              </div>
            </div>;
          })}
        </div>
      </div>}

      {/* Overdue */}
      {overdue.length>0&&<div style={{background:"rgba(220,38,38,.04)",border:"0.5px solid rgba(220,38,38,.18)",borderRadius:12,padding:16,marginBottom:24}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:8}}>
          <span style={{fontSize:16,fontWeight:500,color:"#dc2626"}}>⚠ Overdue cadence tasks</span>
          <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>{overdue.length} CSMs</span>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10}}>
          {overdue.map(c=>{
            const i=lk(c.name)||{};
            return <div key={c.name} style={{...S.card,display:"flex",alignItems:"center",gap:10,cursor:"pointer",padding:12}} onClick={()=>onSelectCSM(c.name)}>
              <div style={{flex:1,minWidth:0}}>
                <div style={{fontSize:12,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(c.name)}</div>
                <div style={{fontSize:13,color:"#808080",marginTop:2}}>{st(i.t||"")}{c.newToday>0?" · "+c.newToday+" new":""}</div>
              </div>
              <div style={{textAlign:"center",flexShrink:0}}>
                <div style={{fontSize:20,fontWeight:500,color:"#dc2626"}}>{c.overdueCount}</div>
                <div style={{fontSize:12,color:"#dc2626"}}>overdue</div>
              </div>
            </div>;
          })}
        </div>
      </div>}

      {/* Coach cards */}
      <div style={{display:"grid",gridTemplateColumns:`repeat(${cols},1fr)`,gap:16,marginBottom:24}}>
        {coaches.map(c=><CoachCard key={c.e} coach={c} csms={csms} onSelectCSM={name=>onSelectCSM(name)} onSelectCoach={onSelectCoach}/>)}
      </div>

      {/* Needs attention */}
      <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
        <span style={{fontSize:16,fontWeight:500,color:"#29355D"}}>🚨 Needs attention</span>
        <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>{attn.length} CSMs</span>
        {!noHistoryData&&<span style={{fontSize:13,color:"#aaa",fontStyle:"italic"}}>based on {dateFilter.replace("_"," ")} data</span>}
      </div>
      <div style={{...S.card,marginBottom:24}}>
        {attn.length===0
          ? <div style={{textAlign:"center",padding:20,color:"#16a34a",fontWeight:500}}>🎉 Everyone on track for this period!</div>
          : <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
              <thead><tr>{["CSM","Team","Skipped","Cadence","On-time %","Overdue","Retention","Revenue"].map((h,j)=><th key={h} style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 8px 8px 0",textAlign:j>=2?"right":"left",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>{h}</th>)}</tr></thead>
              <tbody>{attn.map(c=>{
                const i=lk(c.name)||{};
                const s=getPeriodStats(c);
                const hasSkip=c.skippedCount>0;
                return <tr key={c.name} style={{cursor:"pointer",background:hasSkip?"rgba(127,29,29,.03)":"transparent"}} onClick={()=>onSelectCSM(c.name)}>
                  <td style={{padding:"7px 8px 7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                    <div style={{fontWeight:500,color:hasSkip?"#7f1d1d":"#29355D",display:"flex",alignItems:"center",gap:5}}>
                      {hasSkip&&<span>🚩</span>}{dispName(c.name)}
                    </div>
                    <div style={{fontSize:13,color:"#808080",fontStyle:"italic",marginTop:2}}>
                      {hasSkip?"Continued After 4th Reschedule":s.cadPct===0?"No completions":s.cadPct!=null&&s.cadPct<0.5?"Significantly behind":s.cadPct!=null?"Below 90% target":s.bobRet!=null&&s.bobRet<0.91?"Retention below goal":"Needs review"}
                    </div>
                  </td>
                  <td style={{padding:"7px 8px 7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#808080"}}>{st(i.t||"")}</td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                    {hasSkip?<span style={{fontSize:12,fontWeight:600,padding:"1px 7px",borderRadius:20,background:"rgba(127,29,29,.12)",color:"#7f1d1d"}}>{c.skippedCount}</span>:"--"}
                  </td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                    {s.cadPct!=null?<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(220,38,38,.12)",color:"#991b1b"}}>{Math.round(s.cadPct*100)}%</span>:"--"}
                  </td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",fontWeight:500,color:s.otPct!=null?pc(s.otPct):"#888"}}>
                    {s.otPct!=null?pp(s.otPct):"--"}
                  </td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                    {c.overdueCount>0?<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>{c.overdueCount}</span>:"--"}
                  </td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                    {s.bobRet!=null?<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,
                      background:s.bobRet>=0.91?"rgba(22,163,74,.1)":s.bobRet>=0.85?"rgba(217,119,6,.1)":"rgba(220,38,38,.1)",
                      color:s.bobRet>=0.91?"#166534":s.bobRet>=0.85?"#854d0e":"#991b1b"}}>
                      {pp(s.bobRet)}
                    </span>:"--"}
                  </td>
                  <td style={{padding:"7px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#FF5000",fontWeight:500}}>
                    {s.rev>0?fd(s.rev):"--"}
                  </td>
                </tr>;
              })}</tbody>
            </table>}
      </div>

      {/* Winning this period */}
      <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
        <span style={{fontSize:16,fontWeight:500,color:"#29355D"}}>🏅 On track this period</span>
        <span style={{fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:"rgba(22,163,74,.1)",color:"#166534"}}>{wins.length} CSMs</span>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10}}>
        {wins.map(c=>{
          const i=lk(c.name)||{};
          const s=getPeriodStats(c);
          return <div key={c.name} style={{...S.card,display:"flex",alignItems:"center",gap:10,borderLeft:"3px solid #16a34a",cursor:"pointer",padding:12}} onClick={()=>onSelectCSM(c.name)}>
            <div style={{flex:1,minWidth:0}}>
              <div style={{fontSize:12,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(c.name)}</div>
              <div style={{fontSize:13,color:"#808080",marginTop:2}}>
                {st(i.t||"")}
                {s.cadPct!=null?" · Cad "+Math.round(s.cadPct*100)+"%":""}
                {s.bobRet!=null?" · Ret "+Math.round(s.bobRet*100)+"%":""}
              </div>
            </div>
            {s.rev>0&&<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(255,80,0,.1)",color:"#FF5000",flexShrink:0}}>{fd(s.rev)}</span>}
            {!s.rev&&<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(22,163,74,.12)",color:"#166534",flexShrink:0}}>✓</span>}
          </div>;
        })}
      </div>
    </div>
  );
}


// ── OVERVIEW TAB ───────────────────────────────────────────────────────────
function OverviewView({csms, allCSMs, bobRaw, bobAdj, history, callData, filterCoach, filterCSM, managerCoaches}) {
  const [dateFilter, setDateFilter] = useState("last_week");
  const [customFrom, setCustomFrom] = useState("");
  const [customTo,   setCustomTo]   = useState("");

  // ── Names in scope after coach/CSM filter (mirrors how csms is already filtered upstream) ──
  const inScopeNames = new Set(csms.map(c=>c.name));

  // ── Resolve a name into callData's keys (handles alias mismatches) ──
  const resolveCallCSM = n => callData[n] ? n : (Object.keys(callData).find(k=>norm(k)===n) || n);

  // ── Figure out the latest known date across history + calls, so "yesterday" etc. are relative to real data, not the browser clock ──
  const allHistoryDates = (history||[]).map(r=>r.date).filter(Boolean).sort();
  const allCallDays = Object.values(callData||{}).flatMap(d=>Object.keys(d)).sort();
  const latestKnown = [allHistoryDates[allHistoryDates.length-1], allCallDays[allCallDays.length-1]]
    .filter(Boolean).sort().pop();
  const latestDate = latestKnown ? parseLocalDate(latestKnown) : new Date();

  const range = getDateRange(dateFilter, latestDate, customFrom, customTo);
  const inRange = dateStr => {
    if (!range.from || !range.to) return true; // "all" = no filtering
    const d = parseLocalDate(dateStr);
    return d >= range.from && d <= range.to;
  };

  // ── Filter history rows to the selected date range + in-scope CSMs ──
  const histInRange = (history||[]).filter(r => inScopeNames.has(r.name) && inRange(r.date));

  // ── Sum revenue / cadence / email across the range (these are activity counts) ──
  const sumBy = (arr, key) => arr.reduce((s,r)=>s+(r[key]||0), 0);
  const totalRev   = sumBy(histInRange, "rev");
  const totalMRR   = sumBy(histInRange, "mrr");
  const totalSent  = sumBy(histInRange, "sent");
  const totalOD    = csms.reduce((s,c)=>s+c.overdueCount, 0); // always live, per earlier decision
  const odCsmCount = csms.filter(c=>c.overdueCount>0).length;

  // Email open rate — weighted average using sent as weight (can't simply average rates)
  const emRows = histInRange.filter(r=>r.sent>0 && r.openRate!=null);
  const avgOpen = emRows.length ? sumBy(emRows.map(r=>({v:r.sent*r.openRate})), "v") / sumBy(emRows,"sent") : 0;

  // Cadence on-time — weighted by ontime_total
  const otRows = histInRange.filter(r=>r.otTotal>=1 && r.otPct!=null);
  const avgOT = otRows.length ? sumBy(otRows.map(r=>({v:r.otTotal*r.otPct})), "v") / sumBy(otRows,"otTotal") : 0;

  // ── Retention — prefers the new billing-based Q3 BoB summary (same source
  // as the Book of Business tab's "Q3 BoB (Billing)" view, paced/carry-
  // forward retention). Falls back to the CSV_HISTORY snapshot only when no
  // Q3 BoB data exists for that CSM, then to the live bobRaw/csm.bobRet
  // fields after that. ──
  const getBobRet = (csm) => {
    const bb = billingBobByCsm[norm(csm.name)||csm.name] || billingBobByCsm[csm.name];
    if (bb && bb.pacedRet != null) return bb.pacedRet;
    // Fall back: latest history snapshot within the selected range
    const csmHist = histInRange.filter(r=>r.name===csm.name && r.bobRet!=null).sort((a,b)=>a.date.localeCompare(b.date));
    if (csmHist.length > 0) return csmHist[csmHist.length-1].bobRet;
    // Fall back to live BOB sheet (current state) — only meaningful for "all"/current-ish views
    if (bobRaw && bobRaw.bob) {
      const key = Object.keys(bobRaw.bob).find(k => norm(k)===csm.name || k===csm.name);
      if (key) {
        const d = bobRaw.bob[key];
        const adjKey = bobAdj ? Object.keys(bobAdj).find(k=>norm(k)===csm.name||k===csm.name) : null;
        const lcmDelta = adjKey ? (bobAdj[adjKey].lcmDelta||0) : 0;
        const adjLcm = (d.lcm||0) + lcmDelta;
        return d.boq > 0 ? adjLcm / d.boq : null;
      }
    }
    return csm.bobRet;
  };
  const bobC2 = csms.filter(c=>getBobRet(c)!=null);
  const avgRet = bobC2.length ? bobC2.reduce((s,c)=>s+getBobRet(c),0)/bobC2.length : null;
  const aboveGoal = bobC2.filter(c=>getBobRet(c)>=0.91).length;
  const hasRetentionHistory = histInRange.some(r=>r.bobRet!=null);

  // ── Call data aggregation over the same date range ──
  const callDaysInRange = allCallDays.filter(inRange);
  const aggCalls = (names) => {
    const acc = {completed:0, noShow:0, cancelled:0, total:0, byCsm:{}};
    names.forEach(n=>{
      const key = resolveCallCSM(n);
      callDaysInRange.forEach(day=>{
        const dData = (callData[key]||{})[day] || {};
        Object.values(dData).forEach(d=>{
          if (!acc.byCsm[n]) acc.byCsm[n] = {completed:0,noShow:0,cancelled:0,total:0};
          acc.byCsm[n].completed += d.completed||0;
          acc.byCsm[n].noShow    += d.noShow||0;
          acc.byCsm[n].cancelled += d.cancelled||0;
          acc.byCsm[n].total      = acc.byCsm[n].completed + acc.byCsm[n].noShow + acc.byCsm[n].cancelled;
          acc.completed += d.completed||0;
          acc.noShow    += d.noShow||0;
          acc.cancelled += d.cancelled||0;
        });
      });
    });
    acc.total = acc.completed + acc.noShow + acc.cancelled;
    acc.compRate = acc.total>0 ? acc.completed/acc.total : 0;
    return acc;
  };
  const callTotals = aggCalls(csms.map(c=>c.name));
  const compColor = r => r>=0.85?"#16a34a":r>=0.70?"#d97706":"#dc2626";

  // ── Revenue + retention by team (revenue summed from history, retention from getBobRet) ──
  const teamRev={};
  histInRange.forEach(r=>{
    const t = r.team || (lk(r.name)&&lk(r.name).t) || "";
    if (t) teamRev[t] = (teamRev[t]||0) + (r.rev||0);
  });
  const trs = Object.entries(teamRev).sort((a,b)=>b[1]-a[1]);
  const maxR = trs[0]&&trs[0][1] || 1;

  const teamRetMap = {};
  csms.forEach(c=>{
    const t = c.team || (lk(c.name)&&lk(c.name).t) || "";
    const ret = getBobRet(c);
    if (t && ret!=null) { if(!teamRetMap[t]) teamRetMap[t]=[]; teamRetMap[t].push(ret); }
  });
  const teamRetList = Object.entries(teamRetMap).map(([t,arr])=>[t, arr.reduce((s,v)=>s+v,0)/arr.length]).sort((a,b)=>b[1]-a[1]);

  // ── Top revenue earners (from history sum, falls back to live csm.rev if no history) ──
  const revByName = {};
  histInRange.forEach(r=>{ revByName[r.name] = (revByName[r.name]||0) + (r.rev||0); });
  const hasRevHistory = Object.keys(revByName).length > 0;
  const topRev = hasRevHistory
    ? csms.map(c=>({name:c.name, rev:revByName[c.name]||0})).filter(c=>c.rev>0).sort((a,b)=>b.rev-a.rev).slice(0,8)
    : [...csms].filter(c=>c.rev>0).sort((a,b)=>b.rev-a.rev).slice(0,8).map(c=>({name:c.name, rev:c.rev}));
  const maxRI = topRev[0]&&topRev[0].rev || 1;

  // ── Call attendance by CSM — worst-first so problem areas surface ──
  const callRows = csms.map(c=>{
    const t = callTotals.byCsm[c.name];
    if (!t || t.total===0) return null;
    return {name:c.name, ...t, rate: t.completed/t.total};
  }).filter(Boolean).sort((a,b)=>a.rate-b.rate);

  const hbar=(name,pct,val,col)=>(
    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8,fontSize:12}}>
      <span style={{width:140,flexShrink:0,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{name}</span>
      <div style={{flex:1,height:4,background:"#ECEEF1",borderRadius:2,overflow:"hidden"}}>
        <div style={{width:Math.min((pct||0)*100,100).toFixed(1)+"%",height:"100%",background:col,opacity:.85,borderRadius:2}}/>
      </div>
      <span style={{width:50,textAlign:"right",fontSize:13,color:"#808080",flexShrink:0}}>{val}</span>
    </div>
  );

  const rangeLabel = dateFilter==="all" ? "All time"
    : range.from && range.to ? range.from.toLocaleDateString("en-US",{month:"short",day:"numeric"})+" – "+range.to.toLocaleDateString("en-US",{month:"short",day:"numeric"})
    : "";

  return (
    <div>
      {/* Period picker */}
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>Team overview</div>
          {rangeLabel&&<div style={{fontSize:13,color:"#808080"}}>{rangeLabel}</div>}
        </div>
        <PeriodPicker value={dateFilter} onChange={v=>{setDateFilter(v);}}
          customFrom={customFrom} customTo={customTo}
          onFromChange={setCustomFrom} onToChange={setCustomTo}
          latestDate={latestKnown}/>
      </div>

      {/* Headline stat cards */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,minmax(0,1fr))",gap:12,marginBottom:14}}>
        <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #FF5000"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Revenue</div>
          <div style={{fontSize:24,fontWeight:600,color:"#FF5000",lineHeight:1,marginBottom:4}}>{fd(totalRev)}</div>
          <div style={{fontSize:12,color:"#808080"}}>MRR {fk(totalMRR)}{!hasRevHistory&&" · current"}</div>
        </div>
        <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #29355D"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Retention</div>
          <div style={{fontSize:24,fontWeight:600,color:avgRet!=null?bc(avgRet,0.91,0.85):"#808080",lineHeight:1,marginBottom:4}}>{avgRet!=null?pp(avgRet):"--"}</div>
          <div style={{fontSize:12,color:"#808080"}}>{aboveGoal} of {bobC2.length} at goal{!hasRetentionHistory&&" · current"}</div>
        </div>
        <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #16a34a"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Call completion</div>
          <div style={{fontSize:24,fontWeight:600,color:compColor(callTotals.compRate),lineHeight:1,marginBottom:4}}>{callTotals.total>0?pp(callTotals.compRate):"--"}</div>
          {callTotals.total>0&&<div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,marginBottom:4,overflow:"hidden"}}>
            <div style={{width:(callTotals.compRate*100).toFixed(1)+"%",height:"100%",background:compColor(callTotals.compRate),borderRadius:3}}/>
          </div>}
          <div style={{fontSize:12,color:"#808080"}}>{callTotals.completed} of {callTotals.total} booked</div>
        </div>
        <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #dc2626"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Overdue tasks</div>
          <div style={{fontSize:24,fontWeight:600,color:"#dc2626",lineHeight:1,marginBottom:4}}>{totalOD}</div>
          <div style={{fontSize:12,color:"#808080"}}>across {odCsmCount} CSMs · current</div>
        </div>
      </div>

      {/* Secondary stat row */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:16}}>
        <div style={S.card}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Cadence on-time</div>
          <div style={{fontSize:20,fontWeight:600,color:otRows.length?bc(avgOT,0.8,0.6):"#808080"}}>{otRows.length?pp(avgOT):"--"}</div>
          <div style={{fontSize:12,color:"#808080"}}>goal 85%+ · {otRows.length} CSM-days tracked</div>
        </div>
        <div style={S.card}>
          <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Email open rate</div>
          <div style={{fontSize:20,fontWeight:600,color:emRows.length?(avgOpen>=0.7?"#16a34a":"#d97706"):"#808080"}}>{emRows.length?pp(avgOpen):"--"}</div>
          <div style={{fontSize:12,color:"#808080"}}>target 70%+ · {totalSent} emails sent</div>
        </div>
      </div>

      {/* Call attendance by CSM — worst first */}
      {callRows.length>0&&<div style={{...S.card,marginBottom:16}}>
        <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:14}}>Call attendance by CSM — needs attention first</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(2,minmax(0,1fr))",gap:"8px 24px"}}>
          {callRows.slice(0,10).map(r=>(
            <div key={r.name} style={{display:"flex",alignItems:"center",gap:10,fontSize:12}}>
              <span style={{width:130,flexShrink:0,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:500}}>{dispName(r.name)}</span>
              <div style={{flex:1,height:5,background:"#ECEEF1",borderRadius:3,overflow:"hidden"}}>
                <div style={{width:Math.min(r.rate*100,100).toFixed(1)+"%",height:"100%",background:compColor(r.rate),borderRadius:3}}/>
              </div>
              <span style={{width:36,textAlign:"right",fontSize:13,fontWeight:600,color:compColor(r.rate),flexShrink:0}}>{(r.rate*100).toFixed(0)}%</span>
            </div>
          ))}
        </div>
      </div>}

      {/* Revenue + Retention by team */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Revenue by team</div>
          {trs.length===0
            ? <div style={{color:"#808080",fontSize:12}}>No revenue in this period</div>
            : trs.map(([t,v])=>hbar(st(t),v/maxR,fk(v),TEAM_COLS[t]||"#888"))}
        </div>
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Retention by team — goal 91%</div>
          {teamRetList.length===0
            ? <div style={{color:"#808080",fontSize:12}}>No retention data available</div>
            : teamRetList.map(([t,v])=>hbar(st(t),v,pp(v),bc(v,0.91,0.85)))}
        </div>
      </div>

      {/* Top revenue earners */}
      {topRev.length>0&&<div style={{...S.card,marginBottom:16}}>
        <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Top CSM revenue</div>
        {topRev.map(c=>hbar(dispName(c.name).split(" ").slice(0,2).join(" "),c.rev/maxRI,fk(c.rev),"#FF5000"))}
      </div>}

      {/* Overdue + Skipped cadence */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16}}>
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Overdue cadence · current</div>
          {csms.filter(c=>c.overdueCount>0).length===0
            ? <div style={{color:"#808080",fontSize:12}}>No overdue tasks</div>
            : csms.filter(c=>c.overdueCount>0).sort((a,b)=>b.overdueCount-a.overdueCount).map(c=>(
              <div key={c.name} style={{display:"flex",alignItems:"center",gap:8,padding:"4px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                <span style={{flex:1,fontSize:12,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(c.name)}</span>
                <span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(220,38,38,.1)",color:"#991b1b"}}>{c.overdueCount}</span>
                {c.newToday>0&&<span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(83,120,252,.1)",color:"#1e3a8a"}}>{c.newToday} new</span>}
              </div>
            ))}
        </div>
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>Skipped cadences — prior day · current</div>
          {csms.filter(c=>(c.skippedCount||0)>0).length===0
            ? <div style={{color:"#808080",fontSize:12}}>No skipped cadences</div>
            : csms.filter(c=>(c.skippedCount||0)>0).sort((a,b)=>b.skippedCount-a.skippedCount).map(c=>(
              <div key={c.name} style={{display:"flex",alignItems:"center",gap:8,padding:"4px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                <span style={{flex:1,fontSize:12,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(c.name)}</span>
                <span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"rgba(217,119,6,.1)",color:"#854d0e"}}>{c.skippedCount} skipped</span>
              </div>
            ))}
        </div>
      </div>
    </div>
  );
}

// ── LEADERBOARD TAB ────────────────────────────────────────────────────────
function LeaderboardView({csms, allCsms, bobRaw, history=[], q2DomoBoq=[], domoBoq=[], q3BobCur=[], q3Supp=[], rawRev=[], cadenceFull=[]}) {
  const [sort, setSort]     = useState({col:"rev", dir:"desc"});
  const [period, setPeriod] = useState("current_quarter");

  // ── Determine current/last quarter labels from today ─────────────────────
  const now  = new Date();
  const yr   = now.getFullYear();
  const qIdx = Math.floor(now.getMonth() / 3); // 0–3

  // Current quarter date range
  const curQStart = new Date(yr, qIdx * 3, 1);
  const curQEnd   = new Date(yr, qIdx * 3 + 3, 0, 23, 59, 59, 999);
  const curQLabel = `Q${qIdx+1} ${yr}`;

  // Last quarter date range
  const lqIdx  = qIdx > 0 ? qIdx - 1 : 3;
  const lqYr   = qIdx > 0 ? yr : yr - 1;
  const lqStart = new Date(lqYr, lqIdx * 3, 1);
  const lqEnd   = new Date(lqYr, lqIdx * 3 + 3, 0, 23, 59, 59, 999);
  const lqLabel  = `Q${lqIdx+1} ${lqYr}`;

  const ytdStart = new Date(yr, 0, 1);
  const ytdEnd   = new Date(yr, now.getMonth(), now.getDate(), 23, 59, 59, 999);

  const OPTS = [
    {k:"last_quarter",    l: lqLabel},
    {k:"current_quarter", l: curQLabel},
    {k:"ytd",             l: `YTD ${yr}`},
  ];

  // ── History filter for the selected period (revenue, cadence, email) ──────
  const periodRange = {
    last_quarter:    {from: lqStart,   to: lqEnd},
    current_quarter: {from: curQStart, to: curQEnd},
    ytd:             {from: ytdStart,  to: ytdEnd},
  }[period];

  const inRange = dateStr => {
    const d = parseLocalDate(dateStr);
    return d >= periodRange.from && d <= periodRange.to;
  };
  const inScopeNames = new Set(csms.map(c=>c.name));
  const histInRange  = (history||[]).filter(r => inScopeNames.has(norm(r.name)||r.name) && inRange(r.date));
  const hasHistory   = histInRange.length > 0;

  // ── Revenue: directly from rawRev (same source as Revenue tab), filtered by quarter ──
  // Quarter strings in rawRev look like "Q2 2026", "Q3 2026", etc.
  const qtrMatchFn = {
    last_quarter:    qtr => qtr === `Q${lqIdx+1} ${lqYr}`,
    current_quarter: qtr => qtr === `Q${qIdx+1} ${yr}`,
    ytd:             qtr => qtr.includes(String(yr)),
  }[period];

  const revByCsm = {};
  (rawRev||[]).forEach(r => {
    const csm = norm((r["CSM Name"]||r["csm_name"]||"").trim());
    if (!csm) return;
    const qtr = (r["Quarter for Consideration"]||r["Quarter"]||"").trim();
    if (!qtrMatchFn(qtr)) return;
    // Computed directly from MRR + OTR rather than trusting "Total Revenue
    // Added" — confirmed against a real submission (Yessica Montero Urena,
    // NSJB Construction) where OTR $ Added was correctly filled in ($99)
    // but the derived Total Revenue Added column was left blank, silently
    // dropping that revenue from every total that read it directly.
    const mrrV = parseFloat(String(r["MRR $ Added"]||r["MRR $"]||r["MRR"]||0).replace(/[$,]/g,""))||0;
    const otrV = parseFloat(String(r["OTR $ Added"]||r["OTR $"]||r["OTR"]||0).replace(/[$,]/g,""))||0;
    const tot = mrrV + otrV;
    revByCsm[csm] = (revByCsm[csm]||0) + tot;
  });

  // ── Cadence, email, on-time: from history snapshots for the period ────────
  const agg = {};
  histInRange.forEach(r => {
    const key = norm(r.name)||r.name; // must match agg[c.name] lookups below — history rows aren't guaranteed to spell names the same way the roster does
    if (!agg[key]) agg[key] = {sent:0, opens:0, cadTotal:0, cadComp:0, otTotal:0, otWsum:0};
    const a = agg[key];
    a.sent     += r.sent||0;
    a.opens    += (r.sent||0)*(r.openRate||0);
    a.cadTotal += r.cadTotal||0;
    a.cadComp  += (r.cadTotal||0)*(r.cadPct!=null ? r.cadPct : 0);
    if (r.otTotal>=1 && r.otPct!=null) { a.otTotal += r.otTotal; a.otWsum += r.otTotal*r.otPct; }
  });

  // ── Cadence % — computed directly from cadenceFull (the same live
  // touchpoint export Coaching/Capacity/BoB already trust), NOT the
  // CSV_HISTORY snapshot above. History rows aren't reliably populated for
  // everyone (e.g. MJ Brielmann had real cadence activity but zero history
  // rows for a given period), so cadence specifically should never depend on
  // that sheet. Completed+Open+Skipped touchpoints due within the selected
  // period count toward the denominator; Completed counts toward the
  // numerator. Removed/Pending Decision rows are excluded — neither done nor missed.
  const cadFullByCsm = {};
  (cadenceFull||[]).forEach(r => {
    const assigned = String(r["Cadence Member: Assigned"]||"").trim();
    if (!assigned) return;
    const status = String(r["Status"]||"").trim();
    if (status!=="Completed" && status!=="Open" && status!=="Skipped") return;
    const due = new Date(r["Due Date/Time"]);
    if (isNaN(due) || due < periodRange.from || due > periodRange.to) return;
    const key = norm(assigned) || assigned;
    if (!cadFullByCsm[key]) cadFullByCsm[key] = {total:0, completed:0};
    cadFullByCsm[key].total++;
    if (status==="Completed") cadFullByCsm[key].completed++;
  });
  const getCadPct = name => {
    const d = cadFullByCsm[name];
    return (d && d.total>0) ? d.completed/d.total : null;
  };

  // ── BOB retention — computed from Domo BOQ source data, same as BOB tab ───
  // Q2: q2DomoBoq has BOQ + End of Quarter directly per account
  const q2RetByCsm = (() => {
    const m = {};
    (q2DomoBoq||[]).forEach(r => {
      const getCol = (row,...keys) => { for(const k of keys){const found=Object.keys(row).find(x=>x.trim().toLowerCase()===k.toLowerCase());if(found)return row[found];}return ""; };
      const pf = v => parseFloat(String(v||"").replace(/[$,]/g,""))||0;
      const lfSwap = n => { if(!n)return n; const p=n.split(","); return p.length===2?p[1].trim()+" "+p[0].trim():n; };
      const csmRaw = String(getCol(r,"CSM Name")||"").trim();
      if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw)) return;
      const csmName = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      const acct    = String(getCol(r,"Account Name")||"").trim();
      const isAdj   = /adjustment/i.test(acct);
      const boq     = pf(getCol(r,"Beginning of Quarter"));
      const cur     = pf(getCol(r,"End of Quarter"));
      if (!m[csmName]) m[csmName] = {boq:0, cur:0};
      m[csmName].boq += boq;
      if (isAdj) m[csmName].cur += Math.abs(cur);
      else       m[csmName].cur += cur;
    });
    const result = {};
    Object.entries(m).forEach(([k,v]) => { result[k] = v.boq>0 ? v.cur/v.boq : null; });
    return result;
  })();

  // Q3: domoBoq (BOQ) joined with q3BobCur + q3Supp (current)
  const q3RetByCsm = (() => {
    const pf = v => { let s=String(v||"0").trim(); const neg=s.startsWith("(")&&s.endsWith(")"); s=s.replace(/[^0-9.\-]/g,""); const x=parseFloat(s); return isNaN(x)?0:(neg?-x:x); };
    const lfSwap = n => { if(!n)return n; const p=n.split(","); return p.length===2?p[1].trim()+" "+p[0].trim():n; };
    const eidMap = {};
    (domoBoq||[]).forEach(r => {
      const csmRaw = String(r["CSM Name"]||"").trim();
      if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw) || /\bTOTAL$/i.test(csmRaw)) return;
      const eid = String(r["Enterprise ID"]||r["Enterprise Id"]||"").trim().toUpperCase();
      if (!eid || /count/i.test(eid)) return;
      const csmName = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      if (!eidMap[eid]) eidMap[eid] = {csm:csmName, boq:0, net:0};
      eidMap[eid].boq += pf(r["Beginning of Quarter"]);
      eidMap[eid].net += pf(r["MTD Net Billing"]);
    });
    const csmTotals = {};
    Object.values(eidMap).forEach(b => {
      const cur = b.boq + b.net;
      if (!csmTotals[b.csm]) csmTotals[b.csm] = {boq:0, cur:0};
      csmTotals[b.csm].boq += b.boq;
      csmTotals[b.csm].cur += cur;
    });
    const result = {};
    Object.entries(csmTotals).forEach(([k,v]) => { result[k] = v.boq>0 ? v.cur/v.boq : null; });
    return result;
  })();

  // YTD retention: combine Q2 + Q3 BOQ data — sum each CSM's boq and cur across both quarters
  const ytdRetByCsm = (() => {
    const getCol = (row,...keys) => { for(const k of keys){const found=Object.keys(row).find(x=>x.trim().toLowerCase()===k.toLowerCase());if(found)return row[found];}return ""; };
    const pf = v => parseFloat(String(v||"").replace(/[$,]/g,""))||0;
    const lfSwap = n => { if(!n)return n; const p=n.split(","); return p.length===2?p[1].trim()+" "+p[0].trim():n; };
    const totals = {};

    // Add Q2 boq/cur
    (q2DomoBoq||[]).forEach(r => {
      const csmRaw = String(getCol(r,"CSM Name")||"").trim();
      if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw)) return;
      const csmName = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      const acct    = String(getCol(r,"Account Name")||"").trim();
      const isAdj   = /adjustment/i.test(acct);
      const boq     = pf(getCol(r,"Beginning of Quarter"));
      const cur     = pf(getCol(r,"End of Quarter"));
      if (!totals[csmName]) totals[csmName] = {boq:0, cur:0};
      totals[csmName].boq += boq;
      if (isAdj) totals[csmName].cur += Math.abs(cur);
      else       totals[csmName].cur += cur;
    });

    // Add Q3 boq/cur via single source: BOQ + MTD Net Billing
    const q3pf = v => { let s=String(v||"0").trim(); const neg=s.startsWith("(")&&s.endsWith(")"); s=s.replace(/[^0-9.\-]/g,""); const x=parseFloat(s); return isNaN(x)?0:(neg?-x:x); };
    const eidMap = {};
    (domoBoq||[]).forEach(r => {
      const csmRaw = String(r["CSM Name"]||"").trim();
      if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw) || /\bTOTAL$/i.test(csmRaw)) return;
      const eid = String(r["Enterprise ID"]||r["Enterprise Id"]||"").trim().toUpperCase();
      if (!eid || /count/i.test(eid)) return;
      const csmName = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      if (!eidMap[eid]) eidMap[eid] = {csm:csmName, boq:0, net:0};
      eidMap[eid].boq += q3pf(r["Beginning of Quarter"]);
      eidMap[eid].net += q3pf(r["MTD Net Billing"]);
    });
    Object.values(eidMap).forEach(b => {
      const cur = b.boq + b.net;
      if (!totals[b.csm]) totals[b.csm] = {boq:0, cur:0};
      totals[b.csm].boq += b.boq;
      totals[b.csm].cur += cur;
    });

    const result = {};
    Object.entries(totals).forEach(([k,v]) => { result[k] = v.boq>0 ? v.cur/v.boq : null; });
    return result;
  })();

  // Pick the right retention map for the selected period
  const retMap = period==="last_quarter" ? q2RetByCsm : period==="current_quarter" ? q3RetByCsm : ytdRetByCsm;

  const getRet = c => {
    // Try canonical name, then display name, then csm.name
    const r = retMap[c.name] ?? retMap[dispName(c.name)] ?? null;
    if (r !== null) return r;
    // Fuzzy fallback: find any key in retMap that norm()s to this csm
    const key = Object.keys(retMap).find(k => norm(k)===c.name);
    return key ? retMap[key] : null;
  };

  // ── Build rows ────────────────────────────────────────────────────────────
  const rows = csms.map(c => {
    const a = agg[c.name]||{};
    return {
      c,
      rev:      revByCsm[c.name]||0,
      cadPct:   getCadPct(c.name),
      otPct:    hasHistory ? (a.otTotal>0  ? a.otWsum/a.otTotal   : null) : (c.otTotal>=3 ? c.otPct  : null),
      bobRet:   getRet(c),
    };
  });

  // ── Build allRows from full org for rank calculation ──────────────────────
  const allRows = (allCsms||csms).map(c => {
    return {
      c,
      rev:    revByCsm[c.name]||0,
      cadPct: getCadPct(c.name),
      bobRet: getRet(c),
    };
  });

  // ── Sort ──────────────────────────────────────────────────────────────────
  const getVal = (row, col) => {
    switch(col) {
      case "rev":    return row.rev>0 ? row.rev : null;
      case "cadPct": return row.cadPct!=null ? row.cadPct : null;
      case "otPct":  return row.otPct!=null ? row.otPct : null;
      case "bobRet": return row.bobRet!=null ? row.bobRet : null;
      default:             return null;
    }
  };
  const sorted = [...rows].sort((a,b) => {
    const av=getVal(a,sort.col), bv=getVal(b,sort.col);
    if(av===null&&bv===null) return a.c.name.localeCompare(b.c.name);
    if(av===null) return 1; if(bv===null) return -1;
    if(av!==bv) return sort.dir==="desc" ? bv-av : av-bv;
    return a.c.name.localeCompare(b.c.name);
  });

  const medals = ["🥇","🥈","🥉"];
  const th = (col,lbl) => (
    <th onClick={()=>setSort(s=>({col, dir:s.col===col&&s.dir==="desc"?"asc":"desc"}))}
      style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 0 8px",textAlign:"right",cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
      {lbl}{sort.col===col?(sort.dir==="desc"?" ▼":" ▲"):<span style={{color:"#ccc",fontSize:9}}> ↕</span>}
    </th>
  );



  const [lbRegion, setLbRegion] = React.useState("all");
  const REG_COL   = {DR:"#FF5000", US:"#29355D", ANZ:"#5378FC"};
  const REG_LABEL = {DR:"Dominican Republic", US:"United States", ANZ:"Australia & NZ"};
  const getReg = c => { const i=lk(c.name)||{}; return i.reg||null; };

  // Filter rows by region
  const regionFiltered = lbRegion==="all" ? sorted : sorted.filter(r=>getReg(r.c)===lbRegion);

  const pp  = p => p==null?"--":(p*100).toFixed(1)+"%";
  const fd  = n => n>0?"$"+n.toLocaleString("en-US",{maximumFractionDigits:0}):"--";
  const pc  = p => p==null?"#aaa":p>=0.9?"#16a34a":p>=0.75?"#d97706":"#dc2626";
  const pcR = p => p==null?"#aaa":p>=0.91?"#16a34a":p>=0.85?"#d97706":"#dc2626";

  const rankBadge = (r, col) => r==null ? "--" : (
    <span style={{fontSize:12,fontWeight:700,padding:"1px 8px",borderRadius:10,
      background:r<=3?col+"22":"rgba(41,53,93,.05)",
      color:r<=3?col:"#aaa",
      border:`0.5px solid ${r<=3?col+"44":"rgba(41,53,93,.08)"}`}}>
      #{r}
    </span>
  );

  const top3 = regionFiltered.slice(0,3);
  const rest = regionFiltered.slice(3);

  return (
    <div style={{maxWidth:1100,margin:"0 auto",position:"relative",overflow:"hidden",paddingTop:8}}>

      {/* Confetti */}
      {[...Array(24)].map((_,i)=>(
        <div key={i} style={{
          position:"absolute",width:7,height:7,borderRadius:2,pointerEvents:"none",zIndex:0,
          left:(i*41%100)+"%",top:(i*17%50)-20,
          background:["#FF5000","#FFD700","#16a34a","#5378FC","#dc2626","#d97706","#6366f1"][i%7],
          animation:`lbC ${2+i%3}s ${(i*0.18).toFixed(1)}s linear infinite`,
        }}/>
      ))}
      <style>{`
        @keyframes lbC{0%{transform:translateY(0) rotate(0deg);opacity:1}100%{transform:translateY(200px) rotate(360deg);opacity:0}}
        @keyframes lbF{0%,100%{transform:translateY(0)}50%{transform:translateY(-5px)}}
        .lb-row:hover{background:rgba(41,53,93,.03)!important;}
      `}</style>

      {/* Header */}
      <div style={{textAlign:"center",marginBottom:20,position:"relative",zIndex:1}}>
        <div style={{fontSize:30,display:"inline-block",animation:"lbF 3s ease-in-out infinite"}}>🏆</div>
        <div style={{fontSize:21,fontWeight:700,color:"#29355D",marginTop:4,marginBottom:2}}>CSM Leaderboard</div>
        <div style={{fontSize:13,color:"#808080",marginBottom:14}}>{curQLabel} · Revenue · Cadence · Retention</div>

        {/* Period pills */}
        <div style={{display:"flex",gap:6,justifyContent:"center",marginBottom:14}}>
          {OPTS.map(({k,l})=>(
            <button key={k} onClick={()=>{setPeriod(k);setSort({col:"rev",dir:"desc"});}}
              style={{padding:"4px 16px",borderRadius:20,fontSize:13,fontWeight:500,cursor:"pointer",
                border:"0.5px solid "+(period===k?"#29355D":"rgba(41,53,93,.2)"),
                background:period===k?"#29355D":"#fff",color:period===k?"#fff":"#808080"}}>
              {l}
            </button>
          ))}
        </div>
      </div>

      {/* Top 3 podium */}
      {top3.length >= 2 && (()=>{
        // Order: 2nd left, 1st center, 3rd right
        const podiumOrder = top3.length>=3 ? [top3[1],top3[0],top3[2]] : [top3[0],top3[1]].filter(Boolean);
        const podiumMedal = top3.length>=3 ? ["🥈","🥇","🥉"] : ["🥇","🥈"];
        // Sizes: center(1st)=large, left(2nd)=medium, right(3rd)=small
        const podiumSize  = top3.length>=3 ? ["md","lg","sm"] : ["lg","md"];
        const podiumPad   = {lg:"22px 16px", md:"16px 13px", sm:"12px 11px"};
        const podiumEmoji = {lg:32, md:24, sm:20};
        const podiumName  = {lg:15, md:13, sm:12};
        const podiumVal   = {lg:16, md:14, sm:13};
        const podiumGrad  = [
          "linear-gradient(135deg,rgba(192,192,192,.15),rgba(168,168,168,.06))",
          "linear-gradient(135deg,rgba(255,215,0,.18),rgba(255,165,0,.08))",
          "linear-gradient(135deg,rgba(205,127,50,.15),rgba(160,82,45,.07))",
        ];
        const podiumBdr = ["rgba(192,192,192,.45)","rgba(255,215,0,.55)","rgba(205,127,50,.4)"];
        return (
          <div style={{display:"grid",gridTemplateColumns:`repeat(${podiumOrder.length},minmax(0,1fr))`,gap:12,maxWidth:600,margin:"0 auto 24px",alignItems:"end",position:"relative",zIndex:1}}>
            {podiumOrder.map(({c,rev,cadPct,bobRet},pi)=>{
              const info = lk(c.name)||{};
              const reg  = getReg(c);
              return (
                <div key={c.name} style={{
                  background:podiumGrad[pi],border:`1.5px solid ${podiumBdr[pi]}`,borderRadius:14,
                  padding:podiumPad[podiumSize[pi]],textAlign:"center"}}>
                  <div style={{fontSize:podiumEmoji[podiumSize[pi]],marginBottom:4}}>{podiumMedal[pi]}</div>
                  <div style={{fontSize:podiumName[podiumSize[pi]],fontWeight:700,color:"#29355D",marginBottom:2}}>{dispName(c.name)}</div>
                  <div style={{fontSize:12,color:"#808080",marginBottom:reg?4:10}}>{st(info.t||c.team)}</div>
                  {reg&&<div style={{fontSize:11,fontWeight:600,color:REG_COL[reg]||"#808080",marginBottom:10}}>{reg}</div>}
                  <div style={{display:"flex",flexDirection:"column",gap:5}}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span style={{fontSize:12,color:"#808080"}}>💰 Rev</span>
                      <span style={{fontSize:podiumVal[podiumSize[pi]],fontWeight:700,color:rev>0?"#FF5000":"#aaa"}}>{fd(rev)}</span>
                    </div>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span style={{fontSize:12,color:"#808080"}}>✅ Cad</span>
                      <span style={{fontSize:podiumVal[podiumSize[pi]],fontWeight:700,color:pc(cadPct)}}>{pp(cadPct)}</span>
                    </div>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span style={{fontSize:12,color:"#808080"}}>📋 Ret</span>
                      <span style={{fontSize:podiumVal[podiumSize[pi]],fontWeight:700,color:pcR(bobRet)}}>{pp(bobRet)}</span>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        );
      })()}

      {/* Sort + Region bar */}
      <div style={{display:"flex",gap:8,marginBottom:14,alignItems:"center",flexWrap:"wrap",position:"relative",zIndex:1}}>
        <span style={{fontSize:13,color:"#808080",fontWeight:500}}>Sort by:</span>
        {[["rev","💰 Revenue","#FF5000"],["cadPct","✅ Cadence","#16a34a"],["bobRet","📋 Retention","#5378FC"]].map(([col,lbl,col2])=>(
          <button key={col} onClick={()=>setSort(s=>({col,dir:s.col===col&&s.dir==="desc"?"asc":"desc"}))}
            style={{padding:"4px 14px",borderRadius:20,fontSize:13,fontWeight:500,cursor:"pointer",
              border:`0.5px solid ${sort.col===col?col2:"rgba(41,53,93,.2)"}`,
              background:sort.col===col?col2+"14":"#fff",
              color:sort.col===col?col2:"#808080"}}>
            {lbl} {sort.col===col?(sort.dir==="desc"?"↓":"↑"):""}
          </button>
        ))}
        <div style={{width:1,height:20,background:"rgba(41,53,93,.15)",margin:"0 4px"}}/>
        <span style={{fontSize:13,color:"#808080",fontWeight:500}}>Region:</span>
        <button onClick={()=>setLbRegion("all")}
          style={{padding:"4px 14px",borderRadius:20,fontSize:12,fontWeight:500,cursor:"pointer",
            border:"0.5px solid "+(lbRegion==="all"?"#29355D":"rgba(41,53,93,.2)"),
            background:lbRegion==="all"?"#29355D":"#fff",color:lbRegion==="all"?"#fff":"#808080"}}>
          All
        </button>
        {["DR","US","ANZ"].map(reg=>(
          <button key={reg} onClick={()=>setLbRegion(r=>r===reg?"all":reg)}
            style={{padding:"4px 14px",borderRadius:20,fontSize:12,fontWeight:500,cursor:"pointer",
              border:`0.5px solid ${REG_COL[reg]}`,
              background:lbRegion===reg?REG_COL[reg]:"#fff",
              color:lbRegion===reg?"#fff":REG_COL[reg]}}>
            {reg} {lbRegion===reg?"✓":""}
          </button>
        ))}
      </div>

      {/* Full table */}
      <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",boxShadow:"0 1px 4px rgba(41,53,93,.06)",position:"relative",zIndex:1}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
          <thead>
            <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.1)"}}>
              <th style={{padding:"10px 12px",textAlign:"left",fontSize:12,color:"#808080",fontWeight:500,width:36}}>#</th>
              <th style={{padding:"10px 12px",textAlign:"left",fontSize:12,color:"#808080",fontWeight:500}}>CSM</th>
              <th style={{padding:"10px 12px",textAlign:"left",fontSize:12,color:"#808080",fontWeight:500}}>Team</th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#FF5000",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}
                onClick={()=>setSort(s=>({col:"rev",dir:s.col==="rev"&&s.dir==="desc"?"asc":"desc"}))}>
                💰 Revenue {sort.col==="rev"?(sort.dir==="desc"?"↓":"↑"):""}
              </th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#FF5000",fontWeight:500,width:80}}>Rank</th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#16a34a",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}
                onClick={()=>setSort(s=>({col:"cadPct",dir:s.col==="cadPct"&&s.dir==="desc"?"asc":"desc"}))}>
                ✅ Cadence {sort.col==="cadPct"?(sort.dir==="desc"?"↓":"↑"):""}
              </th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#16a34a",fontWeight:500,width:80}}>Rank</th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#5378FC",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}
                onClick={()=>setSort(s=>({col:"bobRet",dir:s.col==="bobRet"&&s.dir==="desc"?"asc":"desc"}))}>
                📋 Retention {sort.col==="bobRet"?(sort.dir==="desc"?"↓":"↑"):""}
              </th>
              <th style={{padding:"10px 12px",textAlign:"right",fontSize:12,color:"#5378FC",fontWeight:500,width:80}}>Rank</th>
            </tr>
          </thead>
          <tbody>
            {regionFiltered.map(({c,rev,cadPct,bobRet},i)=>{
              const info = lk(c.name)||{};
              const reg  = getReg(c);
              const tcol = TEAM_COLS[info.t||c.team]||"#888";
              // Compute ranks within the regionFiltered list
              const revRank = [...allRows].filter(r=>r.rev>rev).length+1;
              const cadRank = cadPct==null?null:[...allRows].filter(r=>r.cadPct!=null&&r.cadPct>cadPct).length+1;
              const retRank = bobRet==null?null:[...allRows].filter(r=>r.bobRet!=null&&r.bobRet>bobRet).length+1;
              return (
                <tr key={c.name} className="lb-row"
                  style={{borderBottom:"0.5px solid rgba(41,53,93,.05)",background:i<3?"rgba(255,215,0,.03)":"#fff",transition:"background .1s"}}>
                  <td style={{padding:"10px 12px",fontWeight:700,color:"#aaa",fontSize:15}}>
                    {i===0?"🥇":i===1?"🥈":i===2?"🥉":i+1}
                  </td>
                  <td style={{padding:"10px 12px"}}>
                    <div style={{fontWeight:600,color:"#29355D"}}>{dispName(c.name)}</div>
                    {reg&&<span style={{fontSize:12,fontWeight:600,color:REG_COL[reg]||"#808080"}}>{reg}</span>}
                  </td>
                  <td style={{padding:"10px 12px"}}>
                    <span style={{display:"inline-flex",alignItems:"center",gap:5}}>
                      <span style={{width:7,height:7,borderRadius:"50%",background:tcol,display:"inline-block",flexShrink:0}}/>
                      <span style={{color:"#808080",fontSize:13}}>{st(info.t||c.team)}</span>
                    </span>
                  </td>
                  <td style={{padding:"10px 12px",textAlign:"right",fontWeight:600,color:rev>0?"#FF5000":"#aaa"}}>{fd(rev)}</td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}>{rankBadge(revRank,"#FF5000")}</td>
                  <td style={{padding:"10px 12px",textAlign:"right",fontWeight:600,color:pc(cadPct)}}>{pp(cadPct)}</td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}>{rankBadge(cadRank,"#16a34a")}</td>
                  <td style={{padding:"10px 12px",textAlign:"right",fontWeight:600,color:pcR(bobRet)}}>{pp(bobRet)}</td>
                  <td style={{padding:"10px 12px",textAlign:"right"}}>{rankBadge(retRank,"#5378FC")}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}
// ── TRENDS VIEW ────────────────────────────────────────────────────────────
function TrendsView({history, csms, filterCoach, filterCSM, callData={}, qamc={}, qass={}, trendsTab="performance", setTrendsTab=()=>{}, hideSubTabs=false, callRaw=[], emailToAcct={}}) {
  const [metric, setMetric] = useState("otPct");
  const [view,   setView]         = useState("team"); // "team" | "csm"
  const [callDateFilter, setCallDateFilter] = useState("all");
  const [callCustomFrom, setCallCustomFrom] = useState("");
  const [callCustomTo,   setCallCustomTo]   = useState("");
  const [callSelectedCSM, setCallSelectedCSM] = useState(null);
  const [callSelectedSvc, setCallSelectedSvc] = useState(null);
  const [callCompare, setCallCompare]         = useState(false);
  const [callExpandedCSM, setCallExpandedCSM] = useState(null);
  const [callSortCol, setCallSortCol]         = useState("compRate");
  const [callSortDir, setCallSortDir]         = useState("desc");
  const [qaType, setQaType]                   = useState("mc");
  const [qaMonth, setQaMonth]                 = useState(null);
  const [qaCompare, setQaCompare]             = useState(false);
  const [qaSortCol, setQaSortCol]             = useState("total");
  const [qaSortDir, setQaSortDir]             = useState("asc");

  const weeks = getWeeks(history);
  const trends = buildTrends(history);

  if (weeks.length < 1) {
    return (
      <div style={{...S.card, textAlign:"center", padding:40}}>
        <div style={{fontSize:32, marginBottom:12}}>📊</div>
        <div style={{fontSize:16, fontWeight:500, color:"#29355D", marginBottom:8}}>No trend data yet</div>
        <div style={{fontSize:13, color:"#808080", maxWidth:420, margin:"0 auto", lineHeight:1.6}}>
          The history sheet was found but no valid rows could be parsed.
          Check that the snapshot script is writing date values in YYYY-MM-DD format in column A.
        </div>
      </div>
    );
  }

  const METRICS = [
    {key:"otPct",    label:"On-time %",   format:v=>v!=null?Math.round(v*100)+"%":"--", color:"#5378FC"},
    {key:"cadPct",   label:"Cadence %",   format:v=>v!=null?Math.round(v*100)+"%":"--", color:"#29355D"},
    {key:"openRate", label:"Email open %",format:v=>v!=null?Math.round(v*100)+"%":"--", color:"#d97706"},
    {key:"rev",      label:"Revenue",     format:v=>v!=null&&v>0?"$"+Math.round(v).toLocaleString():"--", color:"#FF5000"},
    {key:"overdueCount", label:"Overdue tasks", format:v=>v!=null&&v>0?v:"--", color:"#dc2626"},
  ];
  const activeMetric = METRICS.find(m=>m.key===metric);

  // Filter CSMs based on coach/CSM filter
  // getDet: look up BOB billing detail — prefers live CSV over hardcoded BOB_DETAIL
  const getDet = n => liveBobDet[n]||liveBobDet[norm(n)]||BOB_DETAIL[n]||BOB_DETAIL[norm(n)]||{};

  const filteredCSMs = csms.filter(c => {
    const i = lk(c.name);
    if (filterCoach && (i&&i.c||c.coach) !== filterCoach) return false;
    if (filterCSM && c.name !== filterCSM) return false;
    return true;
  });
  const csmNames = filteredCSMs.map(c=>c.name);

  // Build team-level weekly aggregates
  const teamWeekly = {};
  COACHES.forEach(coach => {
    const teamCSMs = csmNames.filter(n => { const i=lk(n); return i&&i.c===coach.e; });
    if (teamCSMs.length === 0) return;
    teamWeekly[coach.e] = weeks.map(week => {
      const vals = teamCSMs.map(n => {
        const snap = (trends[n]||[]).find(s=>s.week===week);
        return snap ? snap[metric] : null;
      }).filter(v=>v!=null);
      return vals.length > 0 ? vals.reduce((s,v)=>s+v,0)/vals.length : null;
    });
  });

  // Last two weeks for delta
  const lastWeek = weeks[weeks.length-1];
  const prevWeek = weeks[weeks.length-2];

  const thStyle = {fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 8px 8px 0",textAlign:"left",borderBottom:"0.5px solid rgba(41,53,93,.08)"};
  const thRStyle = {...thStyle, textAlign:"right"};
  const tdStyle = {padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontSize:12};
  const tdRStyle = {...tdStyle, textAlign:"right"};

  // Build context string from trend data for AI analysis
  const buildTrendsContext = () => {
    const lines = [];
    const fmt = v => v!=null ? (Math.round(v*100)+"%") : "n/a";
    const fmtN = v => v!=null ? Math.round(v) : "n/a";

    lines.push("=== TRENDS ANALYSIS — THRYV CSM DASHBOARD ===");
    lines.push("Weeks available: " + weeks.join(", "));
    lines.push("Last snapshot: " + lastWeek + (prevWeek ? " | Previous: " + prevWeek : " | No prior week yet"));
    lines.push("");

    // Team-level summary
    lines.push("=== TEAM RETENTION TRENDS ===");
    COACHES.forEach(coach => {
      const teamCSMs = csmNames.filter(n => { const i=lk(n); return i&&i.c===coach.e; });
      if (!teamCSMs.length) return;
      const getTeamAvg = (week, key) => {
        const vals = teamCSMs.map(n => {
          const snap = (trends[n]||[]).find(s=>s.week===week);
          return snap ? snap[key] : null;
        }).filter(v=>v!=null);
        return vals.length ? vals.reduce((s,v)=>s+v,0)/vals.length : null;
      };
      const last = {
        ot: getTeamAvg(lastWeek,"otPct"),
        cad: getTeamAvg(lastWeek,"cadPct"),
        open: getTeamAvg(lastWeek,"openRate"),
        rev: getTeamAvg(lastWeek,"rev"),
        overdue: getTeamAvg(lastWeek,"overdueCount"),
      };
      const prev = prevWeek ? {
        ot: getTeamAvg(prevWeek,"otPct"),
        cad: getTeamAvg(prevWeek,"cadPct"),
        open: getTeamAvg(prevWeek,"openRate"),
      } : null;
      const delta = (a,b) => a!=null&&b!=null ? (a>b?"↑":"↓") : "";
      lines.push("COACH: " + coach.n + " (" + teamCSMs.length + " CSMs)");
      lines.push("  On-time: " + fmt(last.ot) + (prev?" "+delta(last.ot,prev.ot):"") +
        " | Cadence: " + fmt(last.cad) + (prev?" "+delta(last.cad,prev.cad):"") +
        " | Email open: " + fmt(last.open) + (prev?" "+delta(last.open,prev.open):"") +
        " | Overdue: " + fmtN(last.overdue));
      lines.push("");
    });

    // CSM-level detail — flag notable trends
    lines.push("=== CSM TREND HIGHLIGHTS ===");
    const declining = [], improving = [], consistent = [];
    csmNames.forEach(name => {
      const snaps = (trends[name]||[]).filter(s=>weeks.slice(-3).includes(s.week));
      if (snaps.length < 2) return;
      const last3ot = snaps.map(s=>s.otPct).filter(v=>v!=null);
      if (last3ot.length >= 2) {
        const trend = last3ot[last3ot.length-1] - last3ot[0];
        const latest = last3ot[last3ot.length-1];
        if (trend < -0.05) declining.push({name, metric:"on-time", val:fmt(latest), chg:fmt(trend)});
        else if (trend > 0.05) improving.push({name, metric:"on-time", val:fmt(latest), chg:"+"+fmt(trend)});
        else if (latest < 0.7) consistent.push({name, note:"consistently low on-time "+fmt(latest)});
      }
    });
    if (declining.length) {
      lines.push("📉 DECLINING (on-time dropping >5pp):");
      declining.forEach(d => lines.push("  " + d.name + ": " + d.val + " (" + d.chg + " vs 3wk ago)"));
    }
    if (improving.length) {
      lines.push("📈 IMPROVING (on-time up >5pp):");
      improving.forEach(d => lines.push("  " + d.name + ": " + d.val + " (+" + d.chg + " vs 3wk ago)"));
    }
    if (consistent.length) {
      lines.push("⚠️  CONSISTENTLY LOW:");
      consistent.forEach(d => lines.push("  " + d.name + ": " + d.note));
    }
    lines.push("");

    // All CSM week-by-week table
    lines.push("=== FULL CSM WEEKLY DATA (last " + Math.min(weeks.length,4) + " weeks) ===");
    lines.push("CSM | " + weeks.slice(-4).join(" | ") + " (on-time %)");
    csmNames.forEach(name => {
      const vals = weeks.slice(-4).map(w => {
        const s = (trends[name]||[]).find(x=>x.week===w);
        return s&&s.otPct!=null ? fmt(s.otPct) : "--";
      });
      lines.push(name + " | " + vals.join(" | "));
    });

    return lines.join("\n");
  };

  const [trendsAiCopied, setTrendsAiCopied] = useState(false);

  const runTrendsAI = async () => {
    const ctx = buildTrendsContext();
    const prompt = [
      "You are an expert CSM coaching advisor at Thryv. You have been given week-over-week trend data for the CSM team.",
      "",
      "Analyze this data and provide:",
      "1. TREND SUMMARY - what are the 2-3 most important patterns across the team?",
      "2. CONCERNS - which CSMs or teams are trending in the wrong direction and why?",
      "3. BRIGHT SPOTS - who is improving and what might be driving that?",
      "4. COACHING PRIORITIES - based on trends, what should coaches focus on this week?",
      "5. RECOMMENDED ACTIONS - 3 specific things to do based on the data",
      "",
      "Be specific - cite actual names and numbers. Keep response under 500 words.",
      "",
      "Here is the trend data:",
      "",
      ctx,
    ].join("\n");

    try {
      await navigator.clipboard.writeText(prompt);
    } catch(e) {
      const el = document.createElement("textarea");
      el.value = prompt;
      el.style.position="fixed"; el.style.opacity="0";
      document.body.appendChild(el);
      el.focus(); el.select();
      document.execCommand("copy");
      document.body.removeChild(el);
    }
    setTrendsAiCopied(true);
    setTimeout(() => setTrendsAiCopied(false), 4000);
  };

  return (
    <div>
      {/* Subtab bar */}
      <div style={{display:"flex",gap:4,marginBottom:20,background:"#ECEEF1",borderRadius:10,padding:4,width:"fit-content"}}>
        {!hideSubTabs&&[["performance","📈 Performance"],["calls","📞 Calls"],["qa","🎯 Call QA"]].map(([t,l])=>(
          <button key={t} onClick={()=>setTrendsTab(t)}
            style={{padding:"7px 18px",borderRadius:7,border:"none",fontSize:12,fontWeight:600,cursor:"pointer",
              background:trendsTab===t?"#29355D":"transparent",
              color:trendsTab===t?"#fff":"#808080",
              boxShadow:trendsTab===t?"0 1px 4px rgba(0,0,0,.12)":"none"}}>
            {l}
          </button>
        ))}
      </div>

      {/* Performance tab content */}
      {trendsTab==="performance"&&<div>

      {/* Metric picker + view toggle */}
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:20,flexWrap:"wrap",gap:12}}>
        <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
          {METRICS.map(m=>(
            <button key={m.key} onClick={()=>setMetric(m.key)}
              style={{padding:"6px 14px",fontSize:12,fontWeight:500,borderRadius:20,border:"0.5px solid "+(metric===m.key?m.color:"rgba(41,53,93,.15)"),background:metric===m.key?m.color:"transparent",color:metric===m.key?"#fff":"#29355D",cursor:"pointer"}}>
              {m.label}
            </button>
          ))}
        </div>
        <div style={{display:"flex",alignItems:"center",gap:8}}>
          <div style={{display:"flex",gap:4,background:"#ECEEF1",borderRadius:8,padding:3}}>
            {["team","csm"].map(v=>(
              <button key={v} onClick={()=>setView(v)}
                style={{padding:"5px 14px",fontSize:12,fontWeight:500,borderRadius:6,border:"none",background:view===v?"#fff":"transparent",color:view===v?"#29355D":"#808080",cursor:"pointer",boxShadow:view===v?"0 1px 3px rgba(0,0,0,.1)":"none"}}>
                {v==="team"?"By team":"By CSM"}
              </button>
            ))}
          </div>
          <button onClick={runTrendsAI}
            style={{display:"flex",alignItems:"center",gap:6,padding:"7px 14px",borderRadius:8,border:"none",
              background:trendsAiCopied?"#16a34a":"#FF5000",color:"#fff",
              fontSize:12,fontWeight:600,cursor:"pointer",transition:"background .3s",whiteSpace:"nowrap"}}>
            {trendsAiCopied?"✓ Copied — paste into Claude":"🤖 AI Analysis"}
          </button>
        </div>
      </div>
      {trendsAiCopied&&<div style={{marginBottom:16,padding:"12px 16px",borderRadius:10,
        background:"#29355D",color:"#fff",fontSize:13,lineHeight:1.9,display:"flex",alignItems:"center",gap:16,flexWrap:"wrap"}}>
        <span>📋 <strong>Trend prompt copied!</strong></span>
        <span>1. Open <a href="https://claude.ai/new" target="_blank" rel="noreferrer" style={{color:"#FF5000",fontWeight:700}}>claude.ai/new</a></span>
        <span>2. Click message box</span>
        <span>3. <strong>Ctrl+V</strong> → <strong>Enter</strong></span>
      </div>}

      {/* Summary: last week vs week before */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(140px,1fr))",gap:12,marginBottom:20}}>
        {weeks.slice(-4).map((week, wi, arr) => {
          const prevW = arr[wi-1] || null;
          // All filtered CSMs average for this week
          const vals = csmNames.map(n=>{const s=(trends[n]||[]).find(r=>r.week===week);return s?s[metric]:null;}).filter(v=>v!=null);
          const avg = vals.length ? vals.reduce((s,v)=>s+v,0)/vals.length : null;
          const prevVals = prevW ? csmNames.map(n=>{const s=(trends[n]||[]).find(r=>r.week===prevW);return s?s[metric]:null;}).filter(v=>v!=null) : [];
          const prevAvg = prevVals.length ? prevVals.reduce((s,v)=>s+v,0)/prevVals.length : null;
          const isLatest = wi === arr.length-1;
          return (
            <div key={week} style={{background:isLatest?"#29355D":"#ECEEF1",borderRadius:8,padding:14}}>
              <div style={{fontSize:12,textTransform:"uppercase",color:isLatest?"rgba(255,255,255,.6)":"#808080",fontWeight:500,marginBottom:4}}>{week}{isLatest?" · Latest":""}</div>
              <div style={{fontSize:22,fontWeight:500,color:isLatest?"#fff":"#29355D",lineHeight:1}}>
                {activeMetric.format(avg)}
              </div>
              {prevAvg!=null&&avg!=null&&(
                <TrendArrow curr={avg} prev={prevAvg}
                  isPercent={metric!=="rev"&&metric!=="overdueCount"}
                  higherBetter={metric!=="overdueCount"}/>
              )}
              <div style={{fontSize:13,color:isLatest?"rgba(255,255,255,.5)":"#808080",marginTop:4}}>{vals.length} CSMs</div>
            </div>
          );
        })}
      </div>

      {/* Detail table */}
      {view === "team" ? (
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
            {activeMetric.label} — week over week by team
          </div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={thStyle}>Team</th>
              {weeks.slice(-6).map(w=><th key={w} style={thRStyle}>{w.replace(" "," ")}</th>)}
              <th style={thRStyle}>Trend</th>
            </tr></thead>
            <tbody>
              {COACHES.filter(coach=>{
                if (filterCoach && coach.e!==filterCoach) return false;
                if (filterCSM) { const i=lk(filterCSM); return i&&i.c===coach.e; }
                return true;
              }).map(coach=>{
                const wData = teamWeekly[coach.e] || weeks.map(()=>null);
                const lastVals = wData.slice(-6);
                const curr = wData[wData.length-1];
                const prev = wData[wData.length-2];
                return (
                  <tr key={coach.e}>
                    <td style={tdStyle}>
                      <span style={{display:"inline-block",width:8,height:8,borderRadius:"50%",background:coach.col,marginRight:6,verticalAlign:"middle"}}/>
                      {coach.n}
                    </td>
                    {weeks.slice(-6).map((w,wi)=>{
                      const v = lastVals[wi];
                      return <td key={w} style={{...tdRStyle, fontWeight:500, color:v!=null&&metric!=="rev"&&metric!=="overdueCount"?(metric==="overdueCount"?bc(1-Math.min(v/10,1),0.5,0.2):bc(v,metric==="rev"?0.7:metric==="otPct"?0.8:0.7,0.4)):"#29355D"}}>{activeMetric.format(v)}</td>;
                    })}
                    <td style={tdRStyle}>
                      <Sparkline values={weeks.slice(-8).map(w=>{const d=teamWeekly[coach.e];return d?d[weeks.indexOf(w)]:null;})} color={coach.col} width={60} height={20}/>
                      <TrendArrow curr={curr} prev={prev} isPercent={metric!=="rev"&&metric!=="overdueCount"} higherBetter={metric!=="overdueCount"}/>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      ) : (
        <div style={S.card}>
          <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
            {activeMetric.label} — week over week by CSM
          </div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={thStyle}>CSM</th>
              <th style={thStyle}>Team</th>
              {weeks.slice(-5).map(w=><th key={w} style={thRStyle}>{w}</th>)}
              <th style={thRStyle}>Trend</th>
            </tr></thead>
            <tbody>
              {csmNames.sort().map(name=>{
                const snapshots = trends[name] || [];
                const weekVals = weeks.slice(-5).map(w=>{const s=snapshots.find(r=>r.week===w);return s?s[metric]:null;});
                const curr = weekVals[weekVals.length-1];
                const prev = weekVals[weekVals.length-2];
                const info = lk(name)||{};
                const col = TEAM_COLS[info.t||""]||"#888";
                return (
                  <tr key={name}>
                    <td style={{...tdStyle,fontWeight:500}}>{name}</td>
                    <td style={tdStyle}><span style={{display:"inline-block",width:6,height:6,borderRadius:"50%",background:col,marginRight:4,verticalAlign:"middle"}}/><span style={{color:"#808080"}}>{st(info.t||"")}</span></td>
                    {weekVals.map((v,i)=>(
                      <td key={i} style={{...tdRStyle,fontWeight:500,color:v!=null?(metric==="overdueCount"?( v>0?"#dc2626":"#16a34a"):bc(v,metric==="otPct"?0.8:metric==="rev"?1:0.7,0.4)):"#ccc"}}>{activeMetric.format(v)}</td>
                    ))}
                    <td style={tdRStyle}>
                      <Sparkline values={weekVals} color={col} width={50} height={18}/>
                      <TrendArrow curr={curr} prev={prev} isPercent={metric!=="rev"&&metric!=="overdueCount"} higherBetter={metric!=="overdueCount"}/>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      </div>} {/* end performance tab */}

      {/* ── CALLS TAB ────────────────────────────────────────────────────── */}
      {trendsTab==="calls"&&(()=>{
        const allCallWeeks = getCallWeeks(callData);
        if (allCallWeeks.length === 0) return (
          <div style={{...S.card, marginTop:20, textAlign:"center", padding:32}}>
            <div style={{fontSize:28, marginBottom:10}}>📞</div>
            <div style={{fontSize:15, fontWeight:600, color:"#29355D", marginBottom:6}}>No call data yet</div>
            <div style={{fontSize:12, color:"#808080", lineHeight:1.7, maxWidth:400, margin:"0 auto"}}>
              Paste your weekly bookings export into the <strong>calls</strong> tab — no cleanup needed.
            </div>
          </div>
        );

        // Date filter logic — relative to latest data, not today
        // Parse YYYY-MM-DD as local midnight to avoid UTC offset issues
        const toDate = d => {
          if (!d) return new Date(NaN);
          const parts = String(d).split("-");
          if (parts.length === 3) return new Date(+parts[0], +parts[1]-1, +parts[2]);
          return new Date(d);
        };
        const latestDate = allCallWeeks.length > 0 ? toDate(allCallWeeks[allCallWeeks.length-1]) : new Date();

        // ── Calendar-based filters (Mon–Sun weeks, full calendar months/quarters) ──
        const getMondayOf = d => {
          const dt = new Date(d); dt.setHours(0,0,0,0);
          const day = dt.getDay();
          dt.setDate(dt.getDate() - (day === 0 ? 6 : day - 1));
          return dt;
        };
        const now = filterCSM ? getNowForCsm(filterCSM) : new Date();
        // Single-day shortcuts
        const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);
        const todayEnd   = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
        const yestStart  = new Date(todayStart); yestStart.setDate(todayStart.getDate()-1);
        const yestEnd    = new Date(todayEnd);   yestEnd.setDate(todayEnd.getDate()-1);
        const tmrwStart  = new Date(todayStart); tmrwStart.setDate(todayStart.getDate()+1);
        const tmrwEnd    = new Date(todayEnd);   tmrwEnd.setDate(todayEnd.getDate()+1);
        // This week: Mon–Sun of current calendar week
        const thisWeekMon = getMondayOf(now);
        const thisWeekSun = new Date(thisWeekMon); thisWeekSun.setDate(thisWeekMon.getDate()+6); thisWeekSun.setHours(23,59,59,999);
        // Next week: Mon–Sun of the upcoming calendar week
        const nextWeekMon = new Date(thisWeekMon); nextWeekMon.setDate(thisWeekMon.getDate()+7);
        const nextWeekSun = new Date(nextWeekMon); nextWeekSun.setDate(nextWeekMon.getDate()+6); nextWeekSun.setHours(23,59,59,999);
        // Last week: Mon–Sun of prior calendar week
        const lastWeekMon = new Date(thisWeekMon); lastWeekMon.setDate(thisWeekMon.getDate()-7);
        const lastWeekSun = new Date(thisWeekMon); lastWeekSun.setDate(thisWeekMon.getDate()-1); lastWeekSun.setHours(23,59,59,999);
        // Last month: full prior calendar month
        const lastMonthStart = new Date(now.getFullYear(), now.getMonth()-1, 1);
        const lastMonthEnd   = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59, 999);
        // This month: full current calendar month
        const thisMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
        const thisMonthEnd   = new Date(now.getFullYear(), now.getMonth()+1, 0, 23, 59, 59, 999);
        // Last quarter: full prior calendar quarter
        const curQ = Math.floor(now.getMonth()/3);
        const lastQStartMonth = curQ === 0 ? 9 : (curQ-1)*3;
        const lastQStartYear  = curQ === 0 ? now.getFullYear()-1 : now.getFullYear();
        const lastQStart = new Date(lastQStartYear, lastQStartMonth, 1);
        const lastQEnd   = new Date(lastQStartYear, lastQStartMonth+3, 0, 23, 59, 59, 999);

        const filterWeek = w => {
          const wd = toDate(w);
          if (callDateFilter==="today")        return wd >= todayStart  && wd <= todayEnd;
          if (callDateFilter==="yesterday")    return wd >= yestStart   && wd <= yestEnd;
          if (callDateFilter==="tomorrow")     return wd >= tmrwStart   && wd <= tmrwEnd;
          if (callDateFilter==="this_week")    return wd >= thisWeekMon  && wd <= thisWeekSun;
          if (callDateFilter==="next_week")    return wd >= nextWeekMon  && wd <= nextWeekSun;
          if (callDateFilter==="last_week")    return wd >= lastWeekMon  && wd <= lastWeekSun;
          if (callDateFilter==="last_month")   return wd >= lastMonthStart && wd <= lastMonthEnd;
          if (callDateFilter==="this_month")   return wd >= thisMonthStart && wd <= thisMonthEnd;
          if (callDateFilter==="last_quarter") return wd >= lastQStart   && wd <= lastQEnd;
          if (callDateFilter==="custom" && callCustomFrom && callCustomTo) {
            return wd >= toDate(callCustomFrom) && wd <= toDate(callCustomTo);
          }
          return true; // all
        };
        const callWeeks = allCallWeeks.filter(filterWeek);
        const lastCW  = callWeeks[callWeeks.length-1];
        const prevCW  = callWeeks[callWeeks.length-2];



        // Compare: prior equivalent period
        const priorWeeks = (() => {
          if (!callCompare || callDateFilter === "all") return [];
          const span = callWeeks.length; // number of weeks in current period
          // Find weeks just before the current period
          const currentFirst = callWeeks[0];
          return allCallWeeks.filter(w => w < currentFirst).slice(-span);
        })();
        const hasPrior = callCompare && priorWeeks.length > 0;
        const priorLabel = hasPrior ? (priorWeeks[0] + " – " + priorWeeks[priorWeeks.length-1]) : "";
        const curLabel   = callWeeks.length > 0 ? (callWeeks[0] + (callWeeks.length>1?" – "+lastCW:"")) : "";

        // Aggregate for a specific set of weeks
        const aggForWeeks = (csmList, svcFilter, weeks) => {
          const acc = {completed:0, noShow:0, cancelled:0, scheduled:0, total:0, bySvc:{}, byCsm:{}};
          csmList.forEach(n => {
            weeks.forEach(w => {
              const wData = (callData[resolveCSM(n)]||{})[w]||{};
              Object.entries(wData).forEach(([svc,d])=>{
                if (svcFilter && svc!==svcFilter) return;
                if (!acc.bySvc[svc]) acc.bySvc[svc]={completed:0,noShow:0,cancelled:0,scheduled:0};
                acc.bySvc[svc].completed += d.completed;
                acc.bySvc[svc].noShow    += d.noShow;
                acc.bySvc[svc].cancelled += (d.cancelled||0);
                acc.bySvc[svc].scheduled += (d.scheduled||0);
                if (!acc.byCsm[n]) acc.byCsm[n]={completed:0,noShow:0,cancelled:0,scheduled:0};
                acc.byCsm[n].completed   += d.completed;
                acc.byCsm[n].noShow      += d.noShow;
                acc.byCsm[n].cancelled   += (d.cancelled||0);
                acc.byCsm[n].scheduled   += (d.scheduled||0);
                acc.completed += d.completed;
                acc.noShow    += d.noShow;
                acc.cancelled += (d.cancelled||0);
                acc.scheduled += (d.scheduled||0);
              });
            });
          });
          acc.total = acc.completed + acc.noShow + acc.cancelled + acc.scheduled;
          acc.rate  = acc.completed+acc.noShow>0 ? acc.noShow/(acc.completed+acc.noShow) : 0;
          return acc;
        };

        // CSM filter
        const filtNames = csms.filter(c=>{
          const i=lk(c.name);
          if (filterCoach&&(i&&i.c||c.coach)!==filterCoach) return false;
          if (filterCSM&&c.name!==filterCSM) return false;
          return true;
        }).map(c=>c.name);
        const resolveCSM = n => callData[n] ? n : Object.keys(callData).find(k=>norm(k)===n)||n;
        let callCSMs = filtNames.filter(n=>callData[n]||Object.keys(callData).find(k=>norm(k)===n));

        // Daily average denominator: count distinct days a CSM had ANY appointment
        // This way days off (no calls) don't dilute the average
        const getDailyDays = (csmName) => {
          const key = resolveCSM(csmName);
          const activeDays = new Set(
            callWeeks.filter(day => {
              const wData = (callData[key]||{})[day]||{};
              return Object.values(wData).some(d =>
                d.completed>0 || d.noShow>0 || d.cancelled>0 || d.scheduled>0
              );
            })
          );
          return Math.max(1, activeDays.size);
        };
        // Global daily days — distinct days any CSM had a call in the filtered window
        const dailyDays = Math.max(1, new Set(
          callWeeks.filter(day => callCSMs.some(n => {
            const wData = (callData[resolveCSM(n)]||{})[day]||{};
            return Object.values(wData).some(d => d.completed>0||d.noShow>0||d.cancelled>0||d.scheduled>0);
          }))
        ).size);

        // Apply selected CSM drill-down
        if (callSelectedCSM) callCSMs = callCSMs.filter(n=>n===callSelectedCSM||resolveCSM(n)===callSelectedCSM);

        // Aggregate totals across filtered weeks
        const aggTotals = (csmList, svcFilter) => {
          const acc = {completed:0, noShow:0, cancelled:0, scheduled:0, total:0, bySvc:{}};
          csmList.forEach(n => {
            callWeeks.forEach(w => {
              const wData = (callData[resolveCSM(n)]||{})[w]||{};
              Object.entries(wData).forEach(([svc,d])=>{
                if (svcFilter && svc!==svcFilter) return;
                if (!acc.bySvc[svc]) acc.bySvc[svc]={completed:0,noShow:0,cancelled:0,scheduled:0};
                acc.bySvc[svc].completed += d.completed;
                acc.bySvc[svc].noShow    += d.noShow;
                acc.bySvc[svc].cancelled += (d.cancelled||0);
                acc.bySvc[svc].scheduled += (d.scheduled||0);
                acc.completed += d.completed;
                acc.noShow    += d.noShow;
                acc.cancelled += (d.cancelled||0);
                acc.scheduled += (d.scheduled||0);
              });
            });
          });
          acc.total    = acc.completed + acc.noShow + acc.cancelled + acc.scheduled;
          acc.resolved = acc.completed + acc.noShow; // for rate calculations — excludes scheduled/cancelled
          acc.rate     = acc.resolved>0 ? acc.noShow/acc.resolved : 0;
          return acc;
        };

        const orgTotals  = aggForWeeks(callCSMs, callSelectedSvc, callWeeks);
        const priorTotals= hasPrior ? aggForWeeks(callCSMs, callSelectedSvc, priorWeeks) : null;
        const orgRate    = orgTotals.rate;
        const NO_SHOW_GOAL = 0.08;
        const rateColor = r => r<=0.05?"#16a34a":r<=0.10?"#d97706":"#dc2626";
        const svcTotals = orgTotals.bySvc;
        const deltaColor = d => d < 0 ? "#16a34a" : d > 0 ? "#dc2626" : "#808080";
        const fmtDelta = (a, b, isPct) => {
          if (b==null||b.total===0||a.total===0) return null;
          const d = isPct ? (a.rate - b.rate)*100 : a.total - b.total;
          return {v: (d>0?"+":"")+d.toFixed(isPct?1:0)+(isPct?"pp":""), neg: d<0, pos: d>0};
        };

        // ── Sortable table helpers ──
        const onSort = col => {
          if (callSortCol === col) setCallSortDir(d => d==="asc"?"desc":"asc");
          else { setCallSortCol(col); setCallSortDir(col==="name"?"asc":"desc"); }
        };
        const sortArrow = col => callSortCol===col ? (callSortDir==="asc"?" ↑":" ↓") : " ↕";
        const thBase = {padding:"0 8px 8px 0",fontSize:12,textTransform:"uppercase",fontWeight:500,
          borderBottom:"0.5px solid rgba(41,53,93,.08)",cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"};
        const thActive = col => ({color:callSortCol===col?"#29355D":undefined, fontWeight:callSortCol===col?700:500});

        // ── Export CSV ──
        const exportCallsCSV = () => {
          const allSvcs = new Set();
          callCSMs.forEach(n => {
            callWeeks.forEach(w => {
              Object.keys((callData[resolveCSM(n)]||{})[w]||{}).forEach(s => allSvcs.add(s));
            });
          });
          const svcs = [...allSvcs].sort();

          const dataRows = callCSMs.map(n => {
            const t = aggTotals([n], callSelectedSvc);
            if (t.total === 0) return null;
            const info  = lk(n);
            const coach = info ? COACHES.find(c=>c.e===info.c) : null;
            const compRate = (t.resolved||0)>0 ? (t.completed/t.resolved*100).toFixed(1) : "0.0";
            const csmDaysExp = getDailyDays(n);
            const dailyAvg = (t.total/csmDaysExp).toFixed(2);

            const svcTotalsRow = {};
            svcs.forEach(s => { svcTotalsRow[s] = {completed:0,noShow:0,cancelled:0,scheduled:0,total:0}; });
            callWeeks.forEach(w => {
              const wData = (callData[resolveCSM(n)]||{})[w]||{};
              Object.entries(wData).forEach(([s,d]) => {
                if (svcTotalsRow[s]) {
                  svcTotalsRow[s].completed  += d.completed;
                  svcTotalsRow[s].noShow     += d.noShow;
                  svcTotalsRow[s].cancelled  += (d.cancelled||0);
                  svcTotalsRow[s].scheduled  += (d.scheduled||0);
                  svcTotalsRow[s].total      += d.completed+d.noShow+(d.cancelled||0);
                }
              });
            });

            const row = [
              dispName(n), coach?coach.n:"", info?(info.reg||""):"",
              t.total, t.scheduled||0, t.completed, compRate+"%", t.noShow, t.cancelled||0,
              dailyAvg,
              callWeeks.length>0?callWeeks[0]:"", lastCW||"", dailyDays,
            ];
            svcs.forEach(s => {
              const sd = svcTotalsRow[s];
              row.push(sd.total, sd.completed, sd.noShow, sd.cancelled, (sd.total/dailyDays).toFixed(2));
            });
            return row;
          }).filter(Boolean);

          if (!dataRows.length) return;

          const baseHeaders = ["CSM","Coach","Region","Booked","Scheduled","Completed","Completion Rate",
            "No Shows","Cancelled","Daily Avg","Period Start","Period End","Days in Window"];
          const svcHeaders = svcs.flatMap(s=>[
            s+" — Booked", s+" — Scheduled", s+" — Completed", s+" — No Shows", s+" — Cancelled", s+" — Daily Avg"
          ]);
          const esc = v => { const s=String(v??"").replace(/"/g,'""'); return s.includes(",")||s.includes('"')||s.includes("\n")?'"'+s+'"':s; };
          const csv = [[...baseHeaders,...svcHeaders].map(esc).join(","), ...dataRows.map(r=>r.map(esc).join(","))].join("\n");

          const filterTag = [
            callSelectedCSM ? dispName(callSelectedCSM) : (filterCoach ? (COACHES.find(c=>c.e===filterCoach)||{}).n||"team" : "all"),
            callSelectedSvc ? callSelectedSvc.replace(/ /g,"-") : null,
            callDateFilter !== "all" ? callDateFilter : null,
          ].filter(Boolean).join("_") || "all-csms";

          const a = document.createElement("a");
          a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
          a.download = "calls_"+filterTag+"_"+new Date().toISOString().slice(0,10)+".csv";
          a.click();
        };

        return (
          <div style={{marginTop:24}}>
            {/* Header + date filter */}
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:14,flexWrap:"wrap",gap:8}}>
              <div>
                <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>
                  📞 Call Trends
                  {callSelectedCSM&&<span style={{marginLeft:8,fontSize:12,color:"#FF5000"}}> — {dispName(callSelectedCSM)}</span>}
                  {callSelectedSvc&&<span style={{marginLeft:8,fontSize:12,color:"#FF5000"}}> — {callSelectedSvc}</span>}
                </div>
                <div style={{fontSize:13,color:"#808080"}}>{
                  callDateFilter==="today"        ? `Today — ${todayStart.toLocaleDateString("en-US",{weekday:"long",month:"short",day:"numeric"})}` :
                  callDateFilter==="yesterday"    ? `Yesterday — ${yestStart.toLocaleDateString("en-US",{weekday:"long",month:"short",day:"numeric"})}` :
                  callDateFilter==="tomorrow"     ? `Tomorrow — ${tmrwStart.toLocaleDateString("en-US",{weekday:"long",month:"short",day:"numeric"})}` :
                  callDateFilter==="this_week"    ? `This week (${thisWeekMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${thisWeekSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
                  callDateFilter==="next_week"    ? `Next week (${nextWeekMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${nextWeekSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
                  callDateFilter==="last_week"    ? `Last week (${lastWeekMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${lastWeekSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
                  callDateFilter==="last_month"   ? `${lastMonthStart.toLocaleDateString("en-US",{month:"long",year:"numeric"})}` :
                  callDateFilter==="this_month"   ? `${thisMonthStart.toLocaleDateString("en-US",{month:"long",year:"numeric"})} (to date)` :
                  callDateFilter==="last_quarter" ? `Q${Math.floor(lastQStart.getMonth()/3)+1} ${lastQStart.getFullYear()} (${lastQStart.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${lastQEnd.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
                  callDateFilter==="custom"&&callCustomFrom&&callCustomTo ? `${callCustomFrom} – ${callCustomTo}` :
                  callWeeks.length>0 ? `${callWeeks[0]} – ${lastCW}` : "All data"
                }</div>
              </div>
              <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                {/* Date filter pills */}
                {[["today","Today"],["yesterday","Yesterday"],["tomorrow","Tomorrow"],["this_week","This week"],["next_week","Next week"],["last_week","Last week"],["this_month","This month"],["last_month","Last month"],["last_quarter","Last quarter"],["all","All"],["custom","Custom"]].map(([v,l])=>(
                  <button key={v} onClick={()=>setCallDateFilter(v)}
                    style={{padding:"4px 10px",borderRadius:20,border:"0.5px solid "+(callDateFilter===v?"#29355D":"rgba(41,53,93,.15)"),
                      background:callDateFilter===v?"#29355D":"#fff",color:callDateFilter===v?"#fff":"#808080",
                      fontSize:13,fontWeight:500,cursor:"pointer"}}>
                    {l}
                  </button>
                ))}
                {/* Custom date pickers */}
                {callDateFilter==="custom"&&<>
                  <input type="date" value={callCustomFrom} onChange={e=>setCallCustomFrom(e.target.value)}
                    style={{padding:"4px 8px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",fontSize:13}}/>
                  <span style={{fontSize:13,color:"#808080"}}>to</span>
                  <input type="date" value={callCustomTo} onChange={e=>setCallCustomTo(e.target.value)}
                    style={{padding:"4px 8px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",fontSize:13}}/>
                </>}
                {/* Compare toggle */}
                <button onClick={()=>setCallCompare(c=>!c)}
                  style={{padding:"4px 12px",borderRadius:20,fontSize:13,fontWeight:600,cursor:"pointer",
                    border:"0.5px solid "+(callCompare?"#5378FC":"rgba(41,53,93,.2)"),
                    background:callCompare?"#5378FC":"#fff",
                    color:callCompare?"#fff":"#29355D"}}>
                  ⇄ Compare
                </button>
                {/* Clear filters */}
                {(callSelectedCSM||callSelectedSvc)&&(
                  <button onClick={()=>{setCallSelectedCSM(null);setCallSelectedSvc(null);}}
                    style={{padding:"4px 10px",borderRadius:20,border:"0.5px solid #FF5000",background:"#fff",
                      color:"#FF5000",fontSize:13,fontWeight:500,cursor:"pointer"}}>
                    ✕ Clear filter
                  </button>
                )}
              </div>
            </div>

            {/* Compare banner */}
            {hasPrior&&<div style={{marginBottom:12,padding:"8px 14px",borderRadius:8,background:"rgba(83,120,252,.06)",
              border:"0.5px solid rgba(83,120,252,.2)",fontSize:13,color:"#3b5bdb",display:"flex",gap:16,flexWrap:"wrap"}}>
              <span>🟦 <strong>Current:</strong> {curLabel}</span>
              <span>⇄</span>
              <span>⬜ <strong>Prior:</strong> {priorLabel}</span>
            </div>}

            {/* Org summary tiles — completion-rate focused */}
            {(()=>{
              const resolved = orgTotals.completed + orgTotals.noShow; // rates exclude scheduled
              const compRate = resolved>0 ? orgTotals.completed/resolved : 0;
              const cancelRate = orgTotals.total>0 ? (orgTotals.cancelled||0)/orgTotals.total : 0;
              const compColor = compRate>=0.85?"#16a34a":compRate>=0.70?"#d97706":"#dc2626";
              const priorCompRate = priorTotals&&priorTotals.total>0 ? priorTotals.completed/priorTotals.total : null;
              const tiles = [
                {l:"Total booked", val:orgTotals.total, col:"#29355D", priorVal:priorTotals?.total,
                  pills:[
                    {label:(compRate*100).toFixed(0)+"% completion",  bg:"#dcfce7", fg:"#166534"},
                    {label:(cancelRate*100).toFixed(0)+"% cancelled",  bg:"#fef9c3", fg:"#854d0e"},
                    {label:((orgRate)*100).toFixed(0)+"% no-show",     bg:"#fee2e2", fg:"#991b1b"},
                  ]},
                {l:"Scheduled", val:orgTotals.scheduled||0, sub:"upcoming — not yet completed", col:"#5378FC", bar:null, priorVal:null},
                {l:"Completed", val:orgTotals.completed, sub:(compRate*100).toFixed(1)+"% completion rate", col:compColor, bar:compRate, priorVal:priorTotals?.completed},
                {l:"Cancelled",  val:orgTotals.cancelled||0, sub:(cancelRate*100).toFixed(1)+"% of total booked", col:"#d97706", bar:cancelRate, priorVal:priorTotals?.cancelled},
                {l:"No shows",  val:orgTotals.noShow, sub:(orgRate*100).toFixed(1)+"% — goal <8%", col:rateColor(orgRate), bar:orgRate, priorVal:priorTotals?.noShow},
              ];
              return (
                <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:10,marginBottom:18}}>
                  {tiles.map(t=>{
                    const dVal = hasPrior&&t.priorVal!=null ? t.val - t.priorVal : null;
                    return (
                      <div key={t.l} style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid "+t.col}}>
                        <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>{t.l}</div>
                        <div style={{fontSize:24,fontWeight:600,color:t.col,lineHeight:1,marginBottom:4}}>{t.val}</div>
                        {t.bar!=null&&<div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,marginBottom:5,overflow:"hidden"}}>
                          <div style={{width:Math.min(t.bar*100,100).toFixed(1)+"%",height:"100%",background:t.col,borderRadius:3}}/>
                        </div>}
                        {t.pills&&<div style={{display:"flex",flexWrap:"wrap",gap:4,marginTop:4}}>
                          {t.pills.map(p=><span key={p.label} style={{fontSize:12,fontWeight:500,padding:"2px 6px",borderRadius:20,background:p.bg,color:p.fg}}>{p.label}</span>)}
                        </div>}
                        {!t.pills&&<div style={{fontSize:12,color:"#808080"}}>{t.sub}</div>}
                        {hasPrior&&dVal!=null&&<div style={{fontSize:12,marginTop:3,color:t.l==="No shows"?(dVal<0?"#16a34a":dVal>0?"#dc2626":"#808080"):(dVal>0?"#16a34a":dVal<0?"#dc2626":"#808080"),fontWeight:500}}>
                          {dVal>0?"+":""}{dVal} vs prior
                        </div>}
                      </div>
                    );
                  })}
                </div>
              );
            })()}

            {/* Service breakdown — completion rate bars */}
            {Object.keys(svcTotals).length>0&&(
              <div style={{...S.card,marginBottom:16}}>
                <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:14}}>Completion rate by service type — {curLabel||lastCW}</div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12}}>
                  {Object.entries(svcTotals).sort((a,b)=>{
                    const ta=a[1].completed+a[1].noShow+(a[1].cancelled||0);
                    const tb=b[1].completed+b[1].noShow+(b[1].cancelled||0);
                    return tb-ta;
                  }).map(([svc,d])=>{
                    const tot=d.completed+(d.noShow||0)+(d.cancelled||0);
                    const compRate=tot>0?d.completed/tot:0;
                    const compCol=compRate>=0.85?"#16a34a":compRate>=0.70?"#d97706":"#dc2626";
                    const isSelected=callSelectedSvc===svc;
                    return (
                      <div key={svc} onClick={()=>setCallSelectedSvc(isSelected?null:svc)}
                        style={{padding:"10px 12px",borderRadius:8,cursor:"pointer",
                          background:isSelected?"rgba(41,53,93,.06)":"transparent",
                          border:"0.5px solid "+(isSelected?"#29355D":"rgba(41,53,93,.1)"),
                          transition:"all .15s"}}>
                        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:5}}>
                          <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>
                            {svc}
                            {svc==="Website Call"&&<span style={{marginLeft:6,fontSize:9,fontWeight:700,padding:"2px 6px",borderRadius:20,background:"#5378FC",color:"#fff",verticalAlign:"middle",letterSpacing:"0.05em"}}>NEW</span>}
                          </span>
                          <span style={{fontSize:12,fontWeight:600,color:compCol}}>{(compRate*100).toFixed(0)}%</span>
                        </div>
                        <div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,marginBottom:5,overflow:"hidden"}}>
                          <div style={{width:(compRate*100).toFixed(1)+"%",height:"100%",background:compCol,borderRadius:3}}/>
                        </div>
                        <div style={{fontSize:13,color:"#808080"}}>
                          {d.completed} completed · {d.noShow||0} no-show · {d.cancelled||0} cancelled
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* CSM table */}
            <div style={S.card}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
                <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>
                  CSM call performance{hasPrior?" — current vs prior period":lastCW?" — "+lastCW:""}
                </div>
                <button onClick={exportCallsCSV}
                  style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",
                    background:"#fff",color:"#29355D",fontSize:13,fontWeight:500,cursor:"pointer",
                    whiteSpace:"nowrap"}}>
                  ⬇ Export CSV
                </button>
              </div>

              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr>
                  {[["name","CSM","left","#808080"],["total","Booked","right","#808080"],
                    ["scheduled","Scheduled","right","#5378FC"],
                    ["completed","Completed","right","#16a34a"],["compRate","Completion rate","left","#808080"],
                    ["noShow","No shows","right","#808080"],["cancelled","Cancelled","right","#d97706"]
                  ].map(([col,label,align,baseColor])=>(
                    <th key={col} onClick={()=>onSort(col)}
                      style={{...thBase,...thActive(col),textAlign:align,
                        color:callSortCol===col?"#29355D":baseColor,
                        minWidth:col==="compRate"?140:undefined}}>
                      {label}<span style={{opacity:0.5,fontSize:9}}>{sortArrow(col)}</span>
                    </th>
                  ))}
                  <th onClick={()=>onSort("delta")}
                    style={{...thBase,textAlign:"right",
                      color:callSortCol==="delta"?"#29355D":(hasPrior?"#5378FC":"#808080"),
                      fontWeight:callSortCol==="delta"?700:500}}>
                    {hasPrior?"vs Prior":"vs Prior wk"}<span style={{opacity:0.5,fontSize:9}}>{sortArrow("delta")}</span>
                  </th>
                  <th onClick={()=>onSort("dailyAvg")}
                    style={{...thBase,textAlign:"right",
                      color:callSortCol==="dailyAvg"?"#29355D":"#29355D",
                      fontWeight:callSortCol==="dailyAvg"?700:600}}>
                    Daily Avg<span style={{opacity:0.5,fontSize:9}}>{sortArrow("dailyAvg")}</span>
                  </th>
                </tr></thead>
                <tbody>
                  {callCSMs.map(n=>{
                    // Pre-compute sort values for each CSM
                    const t = aggTotals([n], callSelectedSvc);
                    if (t.total===0) return null;
                    return {n, t};
                  }).filter(Boolean).sort((rowA, rowB)=>{
                    const {n:a, t:ta} = rowA;
                    const {n:b, t:tb} = rowB;
                    const dir = callSortDir==="asc" ? 1 : -1;
                    if (callSortCol==="name")     return dir * dispName(a).localeCompare(dispName(b));
                    if (callSortCol==="total")    return dir * (ta.total - tb.total);
                    if (callSortCol==="completed") return dir * (ta.completed - tb.completed);
                    if (callSortCol==="compRate") {
                      const cA=(ta.resolved||ta.total)>0?ta.completed/(ta.resolved||ta.total):0;
                      const cB=(tb.resolved||tb.total)>0?tb.completed/(tb.resolved||tb.total):0;
                      return dir * (cA - cB);
                    }
                    if (callSortCol==="scheduled") return dir * ((ta.scheduled||0) - (tb.scheduled||0));
                    if (callSortCol==="noShow")   return dir * (ta.noShow - tb.noShow);
                    if (callSortCol==="cancelled") return dir * ((ta.cancelled||0) - (tb.cancelled||0));
                    if (callSortCol==="dailyAvg") return dir * (ta.total - tb.total); // same as booked scaled same
                    if (callSortCol==="delta") {
                      const getDelta = n => {
                        const t = aggTotals([n], callSelectedSvc);
                        if (hasPrior) {
                          const p = aggForWeeks([n], callSelectedSvc, priorWeeks);
                          return (p&&p.total>0&&t.total>0) ? t.rate-p.rate : null;
                        }
                        const tL = lastCW ? (() => { const w=(callData[resolveCSM(n)]||{})[lastCW]||{}; let c=0,ns=0; Object.entries(w).forEach(([s,d])=>{if(!callSelectedSvc||s===callSelectedSvc){c+=d.completed;ns+=d.noShow;}}); return {total:c+ns,rate:c+ns>0?ns/(c+ns):0}; })() : null;
                        const tP = prevCW ? (() => { const w=(callData[resolveCSM(n)]||{})[prevCW]||{}; let c=0,ns=0; Object.entries(w).forEach(([s,d])=>{if(!callSelectedSvc||s===callSelectedSvc){c+=d.completed;ns+=d.noShow;}}); return {total:c+ns,rate:c+ns>0?ns/(c+ns):0}; })() : null;
                        return (tL&&tP&&tL.total>0&&tP.total>0) ? tL.rate-tP.rate : null;
                      };
                      const dA=getDelta(a), dB=getDelta(b);
                      if (dA==null&&dB==null) return 0;
                      if (dA==null) return 1; if (dB==null) return -1;
                      return dir * (dA - dB);
                    }
                    return 0;
                  }).map(({n})=>{
                    const t = aggTotals([n], callSelectedSvc);
                    // Week-over-week delta using last two weeks
                    const tLast = lastCW ? (() => {
                      const wData = (callData[resolveCSM(n)]||{})[lastCW]||{};
                      let c=0,ns=0;
                      Object.entries(wData).forEach(([svc,d])=>{ if(!callSelectedSvc||svc===callSelectedSvc){c+=d.completed;ns+=d.noShow;} });
                      return {completed:c,noShow:ns,total:c+ns,rate:c+ns>0?ns/(c+ns):0};
                    })() : null;
                    const tPrev = prevCW ? (() => {
                      const wData = (callData[resolveCSM(n)]||{})[prevCW]||{};
                      let c=0,ns=0;
                      Object.entries(wData).forEach(([svc,d])=>{ if(!callSelectedSvc||svc===callSelectedSvc){c+=d.completed;ns+=d.noShow;} });
                      return {completed:c,noShow:ns,total:c+ns,rate:c+ns>0?ns/(c+ns):0};
                    })() : null;
                    // Delta: compare mode uses prior period, otherwise week-over-week
                    const csmPrior = hasPrior ? aggForWeeks([n], callSelectedSvc, priorWeeks) : null;
                    const delta = hasPrior
                      ? (csmPrior&&csmPrior.total>0&&t.total>0 ? t.rate-csmPrior.rate : null)
                      : (tLast&&tPrev&&tLast.total>0&&tPrev.total>0 ? tLast.rate-tPrev.rate : null);
                    const deltaRef = hasPrior ? csmPrior : null;
                    const isSelected = callSelectedCSM===n;
                    return (
                    <React.Fragment key={n}>
                      <tr onClick={()=>setCallSelectedCSM(isSelected?null:n)}
                        style={{cursor:"pointer",background:isSelected?"rgba(41,53,93,.04)":"transparent"}}>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontWeight:isSelected?700:500,color:isSelected?"#29355D":"inherit"}}>{dispName(n)}</td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#808080"}}>{t.total}</td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                          {(t.scheduled||0)>0
                            ? <span style={{color:"#5378FC",fontWeight:600}}>{t.scheduled}</span>
                            : <span style={{color:"#ccc"}}>—</span>}
                        </td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#16a34a",fontWeight:500}}>{t.completed}</td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                          {(()=>{
                            const compRate=(t.resolved||0)>0?t.completed/t.resolved:0;
                            const compCol=compRate>=0.85?"#16a34a":compRate>=0.70?"#d97706":"#dc2626";
                            return (
                              <div style={{display:"flex",alignItems:"center",gap:8}}>
                                <div style={{flex:1,height:5,background:"rgba(0,0,0,.08)",borderRadius:3,overflow:"hidden",minWidth:60}}>
                                  <div style={{width:(compRate*100).toFixed(1)+"%",height:"100%",background:compCol,borderRadius:3}}/>
                                </div>
                                <span style={{fontSize:13,fontWeight:600,color:compCol,minWidth:36,textAlign:"right"}}>{(compRate*100).toFixed(0)}%</span>
                              </div>
                            );
                          })()}
                        </td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:t.noShow>0?"#dc2626":"#808080"}}>{t.noShow}</td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:(t.cancelled||0)>0?"#d97706":"#808080"}}>{t.cancelled||0}</td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",fontSize:13}}>
                          {hasPrior&&deltaRef!=null&&<div style={{fontSize:12,color:"#808080"}}>{deltaRef.total} calls / {(deltaRef.completed/Math.max(deltaRef.total,1)*100).toFixed(0)}%</div>}
                          {delta!=null
                            ? <span style={{color:delta>=0?"#16a34a":"#dc2626",fontWeight:500}}>
                                {delta>=0?"↑":"↓"}{Math.abs(delta*100).toFixed(1)}pp
                              </span>
                            : <span style={{color:"#808080"}}>--</span>}
                        </td>
                        <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>
                          {(()=>{
                            const csmDays = getDailyDays(n);
                            const avg = csmDays > 0 ? t.total / csmDays : 0;
                            const isExpanded = callExpandedCSM === n;
                            return (
                              <button onClick={e=>{e.stopPropagation();setCallExpandedCSM(isExpanded?null:n);}}
                                style={{background:isExpanded?"#29355D":"rgba(41,53,93,.07)",border:"none",
                                  borderRadius:6,padding:"3px 8px",cursor:"pointer",
                                  color:isExpanded?"#fff":"#29355D",fontSize:12,fontWeight:600,
                                  transition:"all .15s",whiteSpace:"nowrap"}}>
                                {avg.toFixed(1)}
                                <span style={{fontSize:9,marginLeft:2,opacity:0.6,fontWeight:400}}>{isExpanded?"▲":"▼"} {csmDays}d</span>
                              </button>
                            );
                          })()}
                        </td>
                      </tr>
                      {callExpandedCSM===n&&(()=>{
                        const svcBreakdown = {};
                        callWeeks.forEach(w => {
                          const wData = (callData[resolveCSM(n)]||{})[w]||{};
                          Object.entries(wData).forEach(([svc,d]) => {
                            if (!svcBreakdown[svc]) svcBreakdown[svc]={completed:0,noShow:0,cancelled:0,scheduled:0,total:0};
                            svcBreakdown[svc].completed  += d.completed;
                            svcBreakdown[svc].noShow     += d.noShow;
                            svcBreakdown[svc].cancelled  += (d.cancelled||0);
                            svcBreakdown[svc].scheduled  += (d.scheduled||0);
                            svcBreakdown[svc].total      += d.completed+d.noShow+(d.cancelled||0);
                          });
                        });
                        const svcEntries = Object.entries(svcBreakdown).sort((a,b)=>b[1].total-a[1].total);
                        return (
                          <tr key={n+"_svc"}>
                            <td colSpan={8} style={{padding:"0 0 10px 16px",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                              <div style={{background:"rgba(41,53,93,.03)",borderRadius:8,padding:"10px 14px",
                                border:"0.5px solid rgba(41,53,93,.1)"}}>
                                {(()=>{ const csmDaysExp = getDailyDays(n); return (
                                <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:8}}>
                                  Daily avg by call type — {csmDaysExp} active day{csmDaysExp!==1?"s":""}
                                </div>
                                ); })()}
                                <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
                                  {svcEntries.map(([svc,d])=>{
                                    const avg = d.total / dailyDays;
                                    const compRate = d.total>0 ? d.completed/d.total : 0;
                                    const compCol = compRate>=0.85?"#16a34a":compRate>=0.70?"#d97706":"#dc2626";
                                    const csmDaysExp2 = getDailyDays(n);
                                    return (
                                      <div key={svc} style={{background:"#fff",borderRadius:6,padding:"7px 11px",
                                        border:"0.5px solid rgba(41,53,93,.12)",minWidth:140}}>
                                        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:3}}>
                                          <span style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{svc}</span>
                                          <span style={{fontSize:13,fontWeight:700,color:"#29355D",marginLeft:10}}>{(d.total/csmDaysExp2).toFixed(1)}<span style={{fontSize:9,color:"#808080",fontWeight:400}}>/day</span></span>
                                        </div>
                                        <div style={{fontSize:12,color:"#808080",marginBottom:3}}>
                                          {(d.scheduled||0)>0&&<span style={{color:"#5378FC",fontWeight:500}}>{d.scheduled} scheduled · </span>}
                                          {d.completed} done · {d.noShow} no-show · {d.cancelled} cancel
                                        </div>
                                        <div style={{height:3,background:"rgba(0,0,0,.07)",borderRadius:2,overflow:"hidden"}}>
                                          <div style={{width:(compRate*100).toFixed(1)+"%",height:"100%",background:compCol,borderRadius:2}}/>
                                        </div>
                                        <div style={{fontSize:9,color:compCol,fontWeight:600,marginTop:2}}>{(compRate*100).toFixed(0)}% completion</div>
                                      </div>
                                    );
                                  })}
                                </div>
                              </div>
                            </td>
                          </tr>
                        );
                      })()}
                    </React.Fragment>
                    );
                  }).filter(Boolean)}
                </tbody>
              </table>
            </div>

            {/* Recent Calls — with account details, joined by Client Email against Current SaaS Revenue */}
            {(() => {
              const dayBoundsFor = k => ({
                today: [todayStart, todayEnd], yesterday: [yestStart, yestEnd], tomorrow: [tmrwStart, tmrwEnd],
                this_week: [thisWeekMon, thisWeekSun], next_week: [nextWeekMon, nextWeekSun], last_week: [lastWeekMon, lastWeekSun],
                last_month: [lastMonthStart, lastMonthEnd], last_quarter: [lastQStart, lastQEnd],
              }[k]);
              const bounds = callDateFilter==="custom" && callCustomFrom && callCustomTo
                ? [toDate(callCustomFrom), (()=>{const e=toDate(callCustomTo);e.setHours(23,59,59,999);return e;})()]
                : dayBoundsFor(callDateFilter);

              // Dedup: same key mapCalls already uses for the aggregate stats
              // above (apptTime|email|service) — this raw list was bypassing
              // that entirely, so duplicate rows in the export (the same
              // booking pulled into the sheet more than once) showed up as
              // literal duplicate list entries even though the aggregate
              // tiles/table were already deduped correctly.
              // Same booking rules as the aggregate call stats (see resolveCallBookings): duplicates collapse to one
              // row, and a booking still marked "Scheduled" after its time has passed was rescheduled, so it is not shown.
              const callEntries = (callRaw||[]).map(r => {
                const apptTimeRaw = String(r["Appointment Time"]||r["appointment_time"]||"").trim();
                const staffRaw = String(r["Staff Name"]||r["Staff"]||"").trim();
                const email    = String(r["Client Email"]||r["email"]||"").toLowerCase().trim();
                const svcRaw   = String(r["Service Name"]||r["Service"]||r["Appointment Type"]||"").trim();
                const status   = String(r["Appointment Status"]||r["Status"]||"").trim();
                if (!staffRaw || !apptTimeRaw) return null;
                const d = new Date(apptTimeRaw);
                if (isNaN(d)) return null;
                const statusKey = callStatusKey(status);
                const dayKey = d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
                return {csm: norm(staffRaw)||staffRaw, dayKey, svc: normalizeService(svcRaw)||svcRaw||"Other", svcRaw, email,
                        time: d.getTime(), apptTime: d, status, statusKey, priority: statusKey ? CALL_STATUS_PRIORITY[statusKey] : 0};
              }).filter(Boolean);
              const resolvedCalls = [...resolveCallBookings(callEntries.filter(e=>e.statusKey)), ...callEntries.filter(e=>!e.statusKey)];
              const rows = resolvedCalls.map(e => {
                const csm = e.csm;
                if (filterCSM && csm !== filterCSM) return null;
                if (callSelectedCSM && csm !== callSelectedCSM && norm(csm) !== callSelectedCSM) return null;
                if (callSelectedSvc && e.svc !== callSelectedSvc) return null;
                const i = lk(csm);
                if (filterCoach && (!i || i.c!==filterCoach)) return null;
                if (bounds && (e.apptTime < bounds[0] || e.apptTime > bounds[1])) return null;
                const acctInfo = e.email ? emailToAcct[e.email] : null;
                return {apptTime:e.apptTime, csm, email:e.email, svc:e.svc, status:e.status, acctInfo};
              }).filter(Boolean).sort((a,b)=>b.apptTime-a.apptTime);

              if (rows.length===0) return null;
              const matched = rows.filter(r=>r.acctInfo).length;

              return (
                <div style={{...S.card, marginTop:16}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:4}}>
                    <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>
                      Recent calls with account details — {curLabel||lastCW}
                    </div>
                    <div style={{fontSize:12,color:"#808080"}}>{matched} of {rows.length} matched to an account</div>
                  </div>
                  <div style={{fontSize:11,color:"#aaa",marginBottom:12}}>
                    Matched by Client Email against Current SaaS Revenue's primary contact — a call booked under a different contact at the same company won't match.
                  </div>
                  <div style={{overflowX:"auto"}}>
                    <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                      <thead>
                        <tr>
                          {["Date","CSM","Client Email","Account","EID","Current Revenue","Service","Status"].map(h=>(
                            <th key={h} style={{padding:"6px 10px",textAlign:h==="Current Revenue"?"right":"left",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap"}}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {rows.slice(0,200).map((r,i)=>(
                          <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                            <td style={{padding:"6px 10px",color:"#29355D",whiteSpace:"nowrap"}}>{r.apptTime.toLocaleDateString("en-US",{month:"short",day:"numeric"})}</td>
                            <td style={{padding:"6px 10px",color:"#29355D",fontWeight:500}}>{dispName(r.csm)}</td>
                            <td style={{padding:"6px 10px",color:"#808080"}}>{r.email||"—"}</td>
                            <td style={{padding:"6px 10px",color:r.acctInfo?"#29355D":"#aaa",fontWeight:r.acctInfo?500:400}}>{r.acctInfo?r.acctInfo.account:"No match"}</td>
                            <td style={{padding:"6px 10px",color:"#808080",fontFamily:"monospace",fontSize:11}}>{r.acctInfo?r.acctInfo.eid:"—"}</td>
                            <td style={{padding:"6px 10px",textAlign:"right",color:"#29355D"}}>{r.acctInfo?(r.acctInfo.currency||"$")+r.acctInfo.revenue.toLocaleString("en-US",{maximumFractionDigits:0}):"—"}</td>
                            <td style={{padding:"6px 10px",color:"#808080"}}>{r.svc}</td>
                            <td style={{padding:"6px 10px",color:"#808080"}}>{r.status||"—"}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    {rows.length>200 && <div style={{fontSize:11,color:"#aaa",marginTop:8,textAlign:"center"}}>Showing first 200 of {rows.length} calls in this period.</div>}
                  </div>
                </div>
              );
            })()}
          </div>
        );
      })()}

      {/* ── CALL QA TAB ──────────────────────────────────────────────────── */}
      {trendsTab==="qa"&&(()=>{
        const MC_CRITERIA = [
          {key:"pre_kickoff_email",      label:"Pre-Kickoff Email"},
          {key:"defined_csm_role",       label:"Defined CSM Role"},
          {key:"presented_journey_deck", label:"Journey Deck"},
          {key:"confirmed_priorities",   label:"Confirmed Priorities"},
          {key:"next_call_agenda",       label:"Next Call Agenda"},
          {key:"provided_actionable_task",label:"Actionable Task"},
          {key:"wrapup_email",           label:"Wrap-Up Email"},
        ];
        const SS_CRITERIA = [
          {key:"rapport_building",        label:"Rapport Building"},
          {key:"presented_journey_deck",  label:"Journey Deck"},
          {key:"agenda_open_items",       label:"Agenda / Open Items"},
          {key:"next_call_agenda",        label:"Next Call Agenda"},
          {key:"provided_actionable_task",label:"Actionable Task"},
          {key:"wrapup_email",            label:"Wrap-Up Email"},
          {key:"cer_notes",               label:"CER Notes"},
        ];
        const GOAL = 0.93;
        const scoreColor = v => v==null?"#e5e7eb":v>=0.93?"#16a34a":v>=0.80?"#d97706":"#dc2626";
        const scoreBg    = v => v==null?"rgba(0,0,0,.04)":v>=0.93?"rgba(22,163,74,.1)":v>=0.80?"rgba(217,119,6,.1)":"rgba(220,38,38,.1)";
        const fmtPct     = v => v==null?"N/A":(v*100).toFixed(1)+"%";

        const data = qaType==="mc" ? qamc : qass;
        const criteria = qaType==="mc" ? MC_CRITERIA : SS_CRITERIA;
        const months = Object.keys(data).sort();
        const activeMonth = qaMonth || months[months.length-1];
        const prevMonth = months[months.indexOf(activeMonth)-1];
        const hasData = months.length > 0;

        if (!hasData) return (
          <div style={{...S.card, marginTop:20, textAlign:"center", padding:32}}>
            <div style={{fontSize:28, marginBottom:10}}>🎯</div>
            <div style={{fontSize:15, fontWeight:600, color:"#29355D", marginBottom:6}}>No QA data yet</div>
            <div style={{fontSize:12, color:"#808080", lineHeight:1.7, maxWidth:440, margin:"0 auto"}}>
              Add your QA data to the <strong>qa mc</strong> and <strong>qa ss</strong> tabs in Google Sheets.<br/>
              Columns: <code>month, csm_name, audits, total_achievement</code> + criterion scores.
            </div>
          </div>
        );

        // Filter CSMs by coach/csm filter
        const filtNames = csms.filter(c=>{
          const i=lk(c.name);
          if (filterCoach&&(i&&i.c||c.coach)!==filterCoach) return false;
          if (filterCSM&&c.name!==filterCSM) return false;
          return true;
        }).map(c=>c.name);

        const monthData = data[activeMonth] || {};
        const prevData  = prevMonth ? (data[prevMonth]||{}) : {};

        // Filter to visible CSMs
        const visibleCSMs = Object.keys(monthData).filter(n => {
          if (filtNames.length === 0) return true;
          return filtNames.some(fn => fn===n || norm(fn)===n || fn===norm(n));
        }).sort((a,b) => {
          const va = qaSortCol==="total" ? (monthData[a]?.total||0) : (monthData[a]?.criteria[qaSortCol]||0);
          const vb = qaSortCol==="total" ? (monthData[b]?.total||0) : (monthData[b]?.criteria[qaSortCol]||0);
          return qaSortDir==="asc" ? va-vb : vb-va;
        });

        // Team averages
        const teamAvg = col => {
          const vals = visibleCSMs.map(n => col==="total" ? monthData[n]?.total : monthData[n]?.criteria[col]).filter(v=>v!=null);
          return vals.length ? vals.reduce((s,v)=>s+v,0)/vals.length : null;
        };
        const prevTeamAvg = col => {
          const vals = visibleCSMs.map(n => col==="total" ? prevData[n]?.total : prevData[n]?.criteria[col]).filter(v=>v!=null);
          return vals.length ? vals.reduce((s,v)=>s+v,0)/vals.length : null;
        };

        const totalAudits = visibleCSMs.reduce((s,n)=>s+(monthData[n]?.audits||0),0);
        const belowGoal   = visibleCSMs.filter(n=>(monthData[n]?.total||0)<0.80);

        // ── Sortable table helpers ──
        const onSort = col => {
          if (callSortCol === col) setCallSortDir(d => d==="asc"?"desc":"asc");
          else { setCallSortCol(col); setCallSortDir(col==="name"?"asc":"desc"); }
        };
        const sortArrow = col => callSortCol===col ? (callSortDir==="asc"?" ↑":" ↓") : " ↕";
        const thBase = {padding:"0 8px 8px 0",fontSize:12,textTransform:"uppercase",fontWeight:500,
          borderBottom:"0.5px solid rgba(41,53,93,.08)",cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"};
        const thActive = col => ({color:callSortCol===col?"#29355D":undefined, fontWeight:callSortCol===col?700:500});

                return (
          <div style={{marginTop:24}}>
            {/* Header controls */}
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
              {/* Report type toggle */}
              <div style={{display:"flex",gap:4,background:"#ECEEF1",borderRadius:8,padding:3}}>
                {[["mc","MC Activation"],["ss","Setup & Strategy"]].map(([v,l])=>(
                  <button key={v} onClick={()=>setQaType(v)}
                    style={{padding:"6px 14px",fontSize:12,fontWeight:600,borderRadius:6,border:"none",cursor:"pointer",
                      background:qaType===v?"#29355D":"transparent",color:qaType===v?"#fff":"#808080"}}>
                    {l}
                  </button>
                ))}
              </div>
              {/* Month picker */}
              <div style={{display:"flex",gap:6,alignItems:"center",flexWrap:"wrap"}}>
                <span style={{fontSize:13,color:"#808080"}}>Month:</span>
                {months.map(m=>(
                  <button key={m} onClick={()=>setQaMonth(m)}
                    style={{padding:"4px 10px",borderRadius:20,fontSize:13,fontWeight:500,cursor:"pointer",
                      border:"0.5px solid "+(activeMonth===m?"#29355D":"rgba(41,53,93,.15)"),
                      background:activeMonth===m?"#29355D":"#fff",
                      color:activeMonth===m?"#fff":"#808080"}}>
                    {formatMonthLabel(m)}
                  </button>
                ))}
                {prevMonth&&<button onClick={()=>setQaCompare(c=>!c)}
                  style={{padding:"4px 12px",borderRadius:20,fontSize:13,fontWeight:600,cursor:"pointer",
                    border:"0.5px solid "+(qaCompare?"#5378FC":"rgba(41,53,93,.2)"),
                    background:qaCompare?"#5378FC":"#fff",color:qaCompare?"#fff":"#29355D"}}>
                  ⇄ vs {formatMonthLabel(prevMonth)}
                </button>}
              </div>
            </div>

            {/* Summary tiles */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:16}}>
              {[
                {l:"Total Audits",   v:totalAudits,                        col:"#29355D", sub:formatMonthLabel(activeMonth)},
                {l:"Team Average",   v:fmtPct(teamAvg("total")),           col:scoreColor(teamAvg("total")), sub:"Goal: 93%"},
                {l:"Above Goal ≥93%",v:visibleCSMs.filter(n=>(monthData[n]?.total||0)>=0.93).length, col:"#16a34a", sub:"of "+visibleCSMs.length+" CSMs"},
                {l:"Below 80%",      v:belowGoal.length,                   col:belowGoal.length>0?"#dc2626":"#16a34a", sub:belowGoal.length>0?belowGoal.map(n=>dispName(n)).slice(0,2).join(", ")+(belowGoal.length>2?" +more":""):"All above 80%"},
              ].map(t=>(
                <div key={t.l} style={{background:"#ECEEF1",borderRadius:8,padding:"12px 14px",borderTop:"2px solid "+t.col}}>
                  <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>{t.l}</div>
                  <div style={{fontSize:22,fontWeight:600,color:t.col,lineHeight:1}}>{t.v}</div>
                  <div style={{fontSize:12,color:"#808080",marginTop:3}}>{t.sub}</div>
                </div>
              ))}
            </div>

            {/* Criterion team averages bar */}
            <div style={{...S.card,marginBottom:16}}>
              <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
                Team averages by criterion — {formatMonthLabel(activeMonth)}
              </div>
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(140px,1fr))",gap:8}}>
                {criteria.map(cr=>{
                  const cur  = teamAvg(cr.key);
                  const prev = qaCompare ? prevTeamAvg(cr.key) : null;
                  const delta = cur!=null&&prev!=null ? (cur-prev)*100 : null;
                  return (
                    <div key={cr.key} style={{padding:"10px 12px",borderRadius:8,background:scoreBg(cur),
                      border:"0.5px solid rgba(41,53,93,.08)"}}>
                      <div style={{fontSize:12,color:"#808080",marginBottom:4,fontWeight:500}}>{cr.label}</div>
                      <div style={{fontSize:18,fontWeight:600,color:scoreColor(cur)}}>{fmtPct(cur)}</div>
                      {qaCompare&&delta!=null&&<div style={{fontSize:12,marginTop:2,fontWeight:600,
                        color:delta>=0?"#16a34a":"#dc2626"}}>
                        {delta>=0?"↑":"↓"}{Math.abs(delta).toFixed(1)}pp vs prior
                      </div>}
                      {!qaCompare&&cur!=null&&<div style={{marginTop:6,height:3,borderRadius:2,background:"rgba(41,53,93,.08)"}}>
                        <div style={{height:3,borderRadius:2,background:scoreColor(cur),width:Math.min(cur*100,100)+"%"}}/>
                      </div>}
                    </div>
                  );
                })}
              </div>
            </div>

            {/* CSM scorecard table */}
            <div style={S.card}>
              <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12}}>
                CSM scorecard — {formatMonthLabel(activeMonth)}{qaCompare&&prevMonth?" vs "+formatMonthLabel(prevMonth):""}
              </div>
              <div style={{overflowX:"auto"}}>
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:13,minWidth:700}}>
                  <thead><tr>
                    {[{k:"name",l:"CSM"},{k:"audits",l:"Audits"},{k:"total",l:"Overall"},...criteria.map(c=>({k:c.key,l:c.label}))].map(h=>(
                      <th key={h.k} onClick={()=>{if(h.k!=="name"){setQaSortCol(h.k);setQaSortDir(d=>d==="asc"?"desc":"asc");}}}
                        style={{padding:"0 8px 8px 0",textAlign:h.k==="name"?"left":"right",fontSize:12,
                          textTransform:"uppercase",color:qaSortCol===h.k?"#29355D":"#808080",
                          fontWeight:qaSortCol===h.k?700:500,borderBottom:"0.5px solid rgba(41,53,93,.08)",
                          cursor:h.k!=="name"?"pointer":"default",whiteSpace:"nowrap"}}>
                        {h.l}{qaSortCol===h.k?(qaSortDir==="asc"?" ↑":" ↓"):""}
                      </th>
                    ))}
                  </tr></thead>
                  <tbody>
                    {visibleCSMs.map(n=>{
                      const d = monthData[n]||{};
                      const p = qaCompare ? (prevData[n]||{}) : null;
                      return (
                        <tr key={n} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                          <td style={{padding:"7px 8px 7px 0",fontWeight:500,whiteSpace:"nowrap"}}>{dispName(n)}</td>
                          <td style={{padding:"7px 8px 7px 0",textAlign:"right",color:"#808080"}}>{d.audits||"—"}</td>
                          <td style={{padding:"7px 8px 7px 0",textAlign:"right"}}>
                            <span style={{fontSize:13,fontWeight:600,padding:"2px 8px",borderRadius:20,
                              background:scoreBg(d.total),color:scoreColor(d.total)}}>
                              {fmtPct(d.total)}
                            </span>
                            {p&&p.total!=null&&d.total!=null&&<span style={{fontSize:12,marginLeft:4,
                              color:(d.total-p.total)>=0?"#16a34a":"#dc2626"}}>
                              {(d.total-p.total)>=0?"↑":"↓"}{Math.abs((d.total-p.total)*100).toFixed(1)}pp
                            </span>}
                          </td>
                          {criteria.map(cr=>{
                            const v = d.criteria?.[cr.key];
                            const pv = p?.criteria?.[cr.key];
                            return (
                              <td key={cr.key} style={{padding:"7px 8px 7px 0",textAlign:"right"}}>
                                <span style={{fontSize:12,padding:"1px 6px",borderRadius:20,
                                  background:scoreBg(v),color:scoreColor(v)}}>
                                  {fmtPct(v)}
                                </span>
                                {qaCompare&&pv!=null&&v!=null&&<div style={{fontSize:9,
                                  color:(v-pv)>=0?"#16a34a":"#dc2626"}}>
                                  {(v-pv)>=0?"↑":"↓"}{Math.abs((v-pv)*100).toFixed(1)}pp
                                </div>}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}

// ── DAILY DIGEST ────────────────────────────────────────────────────────────
function DigestView({csms, filterCoach, filterCSM, isCsmView, bobRaw, mcChurn, bcChurn,
  liveBobDet, callData, qamc, qass, skippedCSMs, bobAdj, history=[], getDet,
  domoBoq=[], q3BobCur=[], q3Supp=[], billingBobByCsm={}}) {

  // Q3 BOB retention per CSM — from the new billing-based Q3 BoB summary
  // (same source as the Book of Business tab's "Q3 BoB (Billing)" view).
  const q3RetByCsm = billingBobByCsm;

  // Helper: get Q3 BOB entry for a CSM
  const getQ3Bob = csm => {
    const direct = q3RetByCsm[csm.name];
    if (direct) return direct;
    const key = Object.keys(q3RetByCsm).find(k => norm(k)===csm.name);
    return key ? q3RetByCsm[key] : null;
  };

  // getDet fallback if not passed as prop
  const getDetFn = getDet || (n => BOB_DETAIL[n]||BOB_DETAIL[norm(n)]||{});
  const [expanded, setExpanded] = React.useState(null);
  const [aiCopied, setAiCopied] = React.useState(false);
  const [scoreFilter, setScoreFilter] = React.useState("all");

  // ── Signal scoring ──────────────────────────────────────────────────────
  const scoreColor = s => s==="legend"?"#7c3aed":s==="green"?"#16a34a":s==="yellow"?"#d97706":s==="red"?"#dc2626":"#808080";
  const scoreBg    = s => s==="legend"?"rgba(124,58,237,.12)":s==="green"?"rgba(22,163,74,.1)":s==="yellow"?"rgba(217,119,6,.1)":"rgba(220,38,38,.1)";
  const scoreDot   = s => s==="legend"?"👑":s==="green"?"🟢":s==="yellow"?"🟡":"🔴";
  const scoreEmoji = s => s==="legend"?"★":s==="green"?"✓":s==="yellow"?"⚠":s==="red"?"✗":"—";

  const worstScore = scores => {
    const reds    = scores.filter(s=>s==="red").length;
    const yellows = scores.filter(s=>s==="yellow").length;
    const greens  = scores.filter(s=>s==="green"||s==="legend").length;
    if (reds >= 2) return "red";                          // 2+ reds = Needs Love
    if (reds === 1 || yellows > 0) return "yellow";       // 1 red or any yellow = Almost There
    if (greens > 0 && reds === 0 && yellows === 0) {
      if (scores.some(s=>s==="legend")) return "legend";  // all good + legend signal = Legend
      return "green";                                     // all green = Crushing It
    }
    return "gray";
  };

  const isLegend = csm => {
    const sigs = buildSignals(csm);
    const scores = sigs.map(s=>s.score).filter(s=>s!=="gray");
    // Must have no red or yellow signals
    if (scores.some(s=>s==="red"||s==="yellow")) return false;
    // Must have at least one legend signal
    return scores.some(s=>s==="legend");
  };

  // ── Per-CSM signal builder ──────────────────────────────────────────────
  const buildSignals = csm => {
    const signals = [];
    const det = getDetFn(csm.name)||{};
    const skippedForCSM = skippedCSMs.find(s=>s.name===csm.name);
    const liveAccts = Object.entries(csm.liveAccounts||{});
    const overdueAccts = liveAccts.filter(([,tasks])=>tasks.some(t=>t.ov)).map(([n])=>n);

    // Trending data from history snapshots
    const csmHistory = (history||[]).filter(h=>h.name===csm.name||norm(h.name)===csm.name).sort((a,b)=>a.date>b.date?1:-1);
    const latestSnap = csmHistory[csmHistory.length-1];
    const prevSnap   = csmHistory[csmHistory.length-2];
    const trendArrow = (cur, prev) => {
      if (cur==null||prev==null) return "";
      const d = (cur-prev)*100;
      if (Math.abs(d)<0.5) return " (stable)";
      return d>0 ? " ↑"+d.toFixed(1)+"pp vs last wk" : " ↓"+Math.abs(d).toFixed(1)+"pp vs last wk";
    };

    // ── CADENCE ──
    // "Nothing due" = neutral — don't penalize
    const hasDueTasks = csm.dueCount > 0;
    const hasOverdue  = csm.overdueCount > 0;
    const hasSkipped  = skippedForCSM && skippedForCSM.skippedCount > 0;
    const has4th      = skippedForCSM && skippedForCSM.skippedFourthCount > 0;

    // On-time % from latest snapshot — always factors in
    const otPct = latestSnap?.otPct != null ? latestSnap.otPct : null;
    const otScore = otPct==null ? null : otPct>=0.95?"legend":otPct>=0.85?"green":otPct>=0.70?"yellow":"red";

    let cadScore, cadValue;
    if (!hasDueTasks && !hasOverdue && !hasSkipped) {
      // Nothing due yesterday — but still check on-time trend
      if (otScore==="red")    { cadScore="red";    cadValue="No tasks due · on-time trending "+pp(otPct)+" — needs attention"; }
      else if (otScore==="yellow") { cadScore="yellow"; cadValue="No tasks due · on-time trending "+pp(otPct); }
      else if (otScore==="legend") { cadScore="legend"; cadValue="No tasks due · on-time "+pp(otPct)+" — excellent"; }
      else                     { cadScore="green";  cadValue="No tasks due — neutral"+(otPct!=null?" · "+pp(otPct)+" on-time":""); }
    } else if (hasOverdue || hasSkipped) {
      // Has issues — use the worse of daily flags vs on-time trend
      const dailyScore = (has4th || csm.overdueCount >= 3) ? "red" : "yellow";
      const scores = [dailyScore, otScore].filter(Boolean);
      cadScore = scores.includes("red") ? "red" : "yellow";
      cadValue = [
        hasDueTasks ? csm.dueCount+" tasks due" : null,
        hasOverdue  ? csm.overdueCount+" overdue" : null,
        hasSkipped  ? skippedForCSM.skippedCount+" skipped yesterday" : null,
        otPct!=null ? pp(otPct)+" on-time" : null,
      ].filter(Boolean).join(" · ");
    } else {
      // Tasks due, all clear — check on-time trend
      if (otScore==="legend")       { cadScore="legend"; cadValue=csm.dueCount+" tasks due, all clear · "+pp(otPct)+" on-time"; }
      else if (otScore==="yellow")  { cadScore="yellow"; cadValue=csm.dueCount+" tasks due, all clear · on-time "+pp(otPct)+" — needs improvement"; }
      else if (otScore==="red")     { cadScore="red";    cadValue=csm.dueCount+" tasks due, all clear · on-time "+pp(otPct)+" — critical"; }
      else                          { cadScore="green";  cadValue=csm.dueCount+" tasks due, all clear"+(otPct!=null?" · "+pp(otPct)+" on-time":""); }
    }

    const cadDetail = [
      ...overdueAccts.slice(0,4).map(n=>({name:n, note:"Overdue", score:"red"})),
      ...(skippedForCSM?.skippedAccts||[]).slice(0,3).map(a=>({
        name:a.n, note:"Skipped"+(a.is4th?" 🚩 4th reschedule":""), score:a.is4th?"red":"yellow"
      })),
    ];
    // Trending context
    if (latestSnap?.otPct!=null) cadDetail.push({
      name:"On-time trending",
      note: pp(latestSnap.otPct)+trendArrow(latestSnap.otPct, prevSnap?.otPct),
      score:"green", isTrend:true
    });
    if (latestSnap?.cadPct!=null) cadDetail.push({
      name:"Cadence completion trending",
      note: pp(latestSnap.cadPct)+trendArrow(latestSnap.cadPct, prevSnap?.cadPct),
      score:"green", isTrend:true
    });
    signals.push({key:"cad", label:"Cadence", score:cadScore, value:cadValue, detail:cadDetail});

    // ── Q3 BOB RETENTION ── sourced from the billing-based Q3 BoB (same as BOB tab)
    const q3Bob = getQ3Bob(csm);
    const q3Ret  = q3Bob?.pacedRet ?? null;
    const q3Boq  = q3Bob?.boq ?? 0;
    const q3Cur  = q3Bob?.current ?? 0;
    const retScore = q3Ret==null?"gray":q3Ret>=0.99?"legend":q3Ret>=0.91?"green":q3Ret>=0.85?"yellow":"red";
    if (q3Boq>0) signals.push({
      key:"bob", label:"Q3 Retention",
      score: retScore,
      value: q3Ret!=null
        ? pp(q3Ret)+(retScore==="legend"?" — exceptional":retScore==="green"?" — above 91% goal":retScore==="yellow"?" — near goal":" — below 85%")
        : "No Q3 BOB data",
      detail: q3Boq>0 ? [{
        name:"Q3 Book of Business",
        note: fd(q3Boq)+" BOQ → "+fd(q3Cur)+" current"+(q3Ret!=null?" ("+pp(q3Ret)+" retention)":""),
        score: retScore==="gray"?"green":retScore,
        isTrend:true,
      }] : [],
    });

    // ── REVENUE ──
    const revScore = csm.rev>0&&(csm.bobNet||0)>0?"legend":csm.rev>0?"green":csm.bobNet<0?"red":"yellow";
    const revDetail = [];
    if (csm.accts) csm.accts.slice(0,3).forEach(a=>{ if (a.m>0) revDetail.push({name:a.b, note:"MRR "+fd(a.m), score:"green"}); });
    if (q3Boq>0) revDetail.push({
      name:"Q3 BOB",
      note: fd(q3Boq)+" BOQ → "+fd(q3Cur)+" current"+(q3Ret!=null?" ("+pp(q3Ret)+" retention)":""),
      score: q3Ret!=null&&q3Ret>=0.91?"green":q3Ret!=null&&q3Ret>=0.85?"yellow":"red",
      isTrend:true,
    });
    (det.d||[]).slice(0,2).forEach(r=>revDetail.push({name:r.a||r.e, note:fd(r.n)+" "+r.l, score:"red"}));
    signals.push({
      key:"rev", label:"Revenue",
      score: revScore,
      value: revScore==="legend" ? fd(csm.rev)+" MRR added QTD · BOB growing" : csm.rev>0 ? fd(csm.rev)+" MRR added QTD" : q3Boq>0 ? "No revenue QTD · BOB: "+fd(q3Cur) : "No revenue data",
      detail: revDetail,
    });

    // ── CALLS ──
    const callWeeks = Object.keys(callData).length>0
      ? [...new Set(Object.values(callData).flatMap(c=>Object.keys(c)))].sort().slice(-4) : [];
    const csmCallKey = Object.keys(callData).find(k=>norm(k)===csm.name||k===csm.name);
    let callScore="gray", callValue="No call data";
    const callDetail=[];
    if (csmCallKey) {
      let comp=0,ns=0,can=0;
      callWeeks.forEach(w=>{
        Object.values(callData[csmCallKey][w]||{}).forEach(d=>{comp+=d.completed;ns+=d.noShow;can+=d.cancelled||0;});
      });
      const total=comp+ns+can;
      const nsRate=comp+ns>0?ns/(comp+ns):0;
      // Legend: 0 no-shows AND 0 cancelled (perfect period)
      callScore = total===0?"gray":ns===0&&can===0?"legend":nsRate<=0.08?"green":nsRate<=0.15?"yellow":"red";
      callValue = callScore==="legend" ? comp+" completed · 0 no-shows · 0 cancelled — perfect!" : total>0 ? comp+" completed · "+ns+" no-show · "+can+" cancelled" : "No calls this period";
      callWeeks.forEach(w=>{
        Object.entries(callData[csmCallKey][w]||{}).forEach(([svc,d])=>{
          if (d.noShow>0) callDetail.push({name:svc, note:d.noShow+" no-show", score:"red"});
          if ((d.cancelled||0)>0) callDetail.push({name:svc, note:d.cancelled+" cancelled", score:"yellow"});
        });
      });
    }
    signals.push({key:"calls", label:"Calls", score:callScore, value:callValue, detail:callDetail});

    // ── QA ──
    const qaMcMonths=Object.keys(qamc).sort();
    const qaSsMonths=Object.keys(qass).sort();
    const latestMc=qaMcMonths.length>0?qamc[qaMcMonths[qaMcMonths.length-1]]:null;
    const latestSs=qaSsMonths.length>0?qass[qaSsMonths[qaSsMonths.length-1]]:null;
    const mcEntry=latestMc&&(latestMc[csm.name]||latestMc[norm(csm.name)]);
    const ssEntry=latestSs&&(latestSs[csm.name]||latestSs[norm(csm.name)]);
    let qaScore="gray", qaValue="No QA data";
    const qaDetail=[];
    if (mcEntry||ssEntry) {
      const scores=[mcEntry?.total,ssEntry?.total].filter(v=>v!=null);
      const avg=scores.length?scores.reduce((s,v)=>s+v,0)/scores.length:null;
      // Legend: both MC and SS >= 95% (if both exist), or single report >= 95%
      const allAbove95 = scores.length>0 && scores.every(s=>s>=0.95);
      qaScore=avg==null?"gray":allAbove95?"legend":avg>=0.93?"green":avg>=0.80?"yellow":"red";
      qaValue=[mcEntry?"MC: "+pp(mcEntry.total):null,ssEntry?"S&S: "+pp(ssEntry.total):null].filter(Boolean).join(" · ")||"No QA data";
      if (mcEntry?.criteria) Object.entries(mcEntry.criteria).forEach(([k,v])=>{if(v!=null&&v<0.80)qaDetail.push({name:k.replace(/_/g," "),note:pp(v)+" MC",score:"red"});});
      if (ssEntry?.criteria) Object.entries(ssEntry.criteria).forEach(([k,v])=>{if(v!=null&&v<0.80)qaDetail.push({name:k.replace(/_/g," "),note:pp(v)+" S&S",score:"red"});});
    }
    signals.push({key:"qa",label:"QA Score",score:qaScore,value:qaValue,detail:qaDetail});

    // ── CROSS-REFERENCE ──
    const crossRefs=[];
    const churnedAccts=(csm.churnedAccts||[]).map(a=>a.name.toLowerCase());
    (skippedForCSM?.skippedAccts||[]).forEach(a=>{
      const hasDec=(det.d||[]).find(r=>(r.a||"").toLowerCase().includes(a.n.toLowerCase().slice(0,8)));
      if (hasDec) crossRefs.push({name:a.n, note:"Skipped + billing decrease "+fd(hasDec.n), score:"red"});
      if (churnedAccts.some(c=>c.includes(a.n.toLowerCase().slice(0,6))))
        crossRefs.push({name:a.n, note:"Skipped cadence + account churned", score:"red"});
    });
    overdueAccts.slice(0,3).forEach(n=>{
      const hasDec=(det.d||[]).find(r=>(r.a||"").toLowerCase().includes(n.toLowerCase().slice(0,6)));
      if (hasDec) crossRefs.push({name:n, note:"Overdue + billing decrease "+fd(hasDec.n), score:"red"});
    });
    (det.i||[]).slice(0,2).forEach(r=>{
      if (r.n>200) crossRefs.push({name:r.a||r.e, note:"MRR increase +"+fd(r.n)+" "+r.l, score:"green"});
    });
    if (crossRefs.length>0) signals.push({
      key:"xref", label:"Cross-signals",
      score: worstScore(crossRefs.map(c=>c.score)),
      value: crossRefs.length+" account"+(crossRefs.length>1?"s":"")+" flagged",
      detail: crossRefs,
    });

    return signals;
  };

  // ── Visible CSMs ───────────────────────────────────────────────────────
  const visibleCSMs = csms.filter(c=>{
    const i=lk(c.name);
    if (filterCoach&&(i&&i.c||c.coach)!==filterCoach) return false;
    if (filterCSM&&c.name!==filterCSM) return false;
    return true;
  });

  // ── AI prompt builder ─────────────────────────────────────────────────
  const runDigestAI = async () => {
    const lines = ["=== DAILY DIGEST — THRYV CSM TEAM ===",
      "Period: Current quarter",""];
    visibleCSMs.forEach(csm=>{
      const sigs = buildSignals(csm);
      const overall = worstScore(sigs.map(s=>s.score).filter(s=>s!=="gray"));
      lines.push(scoreDot(overall)+" "+csm.name);
      sigs.forEach(s=>{
        if (s.score!=="gray") lines.push("  "+scoreEmoji(s.score)+" "+s.label+": "+s.value);
        (s.detail||[]).filter(d=>d.score!=="green").forEach(d=>lines.push("    → "+d.name+": "+d.note));
      });
      lines.push("");
    });
    const prompt = [
      "You are an expert CSM coaching advisor at Thryv. Review this daily digest and provide:",
      "1. 🏆 TEAM WINS — what went well across the team?",
      "2. 🚨 URGENT — what needs immediate attention today?",
      "3. 📈 OPPORTUNITIES — where is there room to improve?",
      "4. 🎯 COACHING ACTIONS — 3 specific things to do right now",
      "Be specific — cite actual names. Under 400 words.",
      "",
      lines.join("\n"),
    ].join("\n");
    try { await navigator.clipboard.writeText(prompt); }
    catch(e) { const el=document.createElement("textarea");el.value=prompt;document.body.appendChild(el);el.select();document.execCommand("copy");document.body.removeChild(el); }
    setAiCopied(true);
    setTimeout(()=>setAiCopied(false),4000);
  };

  // ── Team rollup ────────────────────────────────────────────────────────
  const teamSignals = () => {
    if (visibleCSMs.length === 0) return [];
    const cats = ["rev","bob","cad","calls","qa"];
    return cats.map(cat=>{
      const scores = visibleCSMs.map(c=>buildSignals(c).find(s=>s.key===cat)?.score).filter(s=>s&&s!=="gray");
      const reds   = scores.filter(s=>s==="red").length;
      const yellows= scores.filter(s=>s==="yellow").length;
      const greens = scores.filter(s=>s==="green").length;
      const overall= reds>0&&reds>greens?"red":yellows>greens?"yellow":greens>0?"green":"gray";
      const labels = {rev:"Revenue",bob:"Retention",cad:"Cadence",calls:"Calls",qa:"QA"};
      return {key:cat, label:labels[cat], score:overall,
        summary: greens+"/"+scores.length+" green"+(reds>0?", "+reds+" red":"")};
    });
  };

  return (
    <div style={{padding:"0 0 40px"}}>
      {/* Header */}
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:20,flexWrap:"wrap",gap:12}}>
        <div>
          <div style={{fontSize:18,fontWeight:700,color:"#29355D"}}>📋 Daily Digest</div>
          <div style={{fontSize:12,color:"#808080",marginTop:2}}>
            {filterCSM?dispName(filterCSM):filterCoach?COACHES.find(c=>c.e===filterCoach)?.n:"Full team"} · Live signals
          </div>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center",flexWrap:"wrap"}}>
          {/* AI button */}
          <button onClick={runDigestAI}
            style={{display:"flex",alignItems:"center",gap:6,padding:"7px 14px",borderRadius:8,
              border:"none",background:aiCopied?"#16a34a":"#FF5000",color:"#fff",
              fontSize:12,fontWeight:600,cursor:"pointer",transition:"background .3s"}}>
            {aiCopied?"✓ Copied!":"🤖 Ask AI"}
          </button>
        </div>
      </div>
      {/* Score filters */}
      {!filterCSM&&<div style={{display:"flex",gap:8,marginBottom:20,flexWrap:"wrap",alignItems:"center"}}>
        {/* All CSMs pill */}
        <button onClick={()=>setScoreFilter("all")}
          style={{padding:"0 20px",height:64,borderRadius:10,fontSize:13,fontWeight:700,cursor:"pointer",
            border:"2px solid "+(scoreFilter==="all"?"#29355D":"rgba(41,53,93,.15)"),
            background:scoreFilter==="all"?"#29355D":"#fff",
            color:scoreFilter==="all"?"#fff":"#808080",transition:"all .15s",flexShrink:0}}>
          All CSMs
        </button>
        {/* Image buttons */}
        {[
          {k:"legend", img:imgLegend, label:"Legend Status"},
          {k:"green",  img:imgCrushingIt},
          {k:"yellow", img:imgAlmostThere},
          {k:"red",    img:imgNeedsLove},
        ].map(f=>(
          <button key={f.k} onClick={()=>setScoreFilter(scoreFilter===f.k?"all":f.k)}
            style={{padding:0,border:scoreFilter===f.k?"2px solid "+( f.k==="legend"?"#7c3aed":f.k==="green"?"#16a34a":f.k==="yellow"?"#d97706":"#dc2626"):"2px solid transparent",
              background:"transparent",cursor:"pointer",borderRadius:10,overflow:"hidden",
              opacity:scoreFilter!=="all"&&scoreFilter!==f.k?0.45:1,
              transform:scoreFilter===f.k?"scale(1.05)":"scale(1)",
              boxShadow:scoreFilter===f.k?"0 4px 16px rgba(0,0,0,.2)":"0 1px 4px rgba(0,0,0,.08)",
              transition:"all .2s",flexShrink:0}}>
            <img src={f.img} alt={f.label||f.k}
              style={{display:"block",height:64,width:280,objectFit:"cover",objectPosition:"center"}}/>
          </button>
        ))}
        {scoreFilter!=="all"&&<span style={{fontSize:12,fontWeight:600,color:"#808080",marginLeft:4}}>
          {scoreFilter==="legend"
            ? visibleCSMs.filter(c=>isLegend(c)).length
            : visibleCSMs.filter(c=>!isLegend(c)&&worstScore(buildSignals(c).map(s=>s.score).filter(s=>s!=="gray"))===scoreFilter).length
          } CSMs
        </span>}
      </div>}

      {aiCopied&&<div style={{marginBottom:16,padding:"10px 16px",borderRadius:10,background:"#29355D",
        color:"#fff",fontSize:12,display:"flex",gap:16,alignItems:"center",flexWrap:"wrap"}}>
        <span>📋 <strong>Digest copied!</strong></span>
        <span>Open <a href="https://claude.ai/new" target="_blank" rel="noreferrer" style={{color:"#FF5000",fontWeight:700}}>claude.ai/new</a></span>
        <span>→ Ctrl+V → Enter</span>
      </div>}

      {/* Team rollup (coach/manager view) */}
      {!filterCSM&&visibleCSMs.length>1&&(()=>{
        const ts = teamSignals();
        const overall = worstScore(ts.map(t=>t.score));
        return (
          <div style={{...S.card,marginBottom:20,borderLeft:"4px solid "+scoreColor(overall)}}>
            <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
              <div style={{fontSize:22}}>{scoreDot(overall)}</div>
              <div>
                <div style={{fontSize:15,fontWeight:700,color:"#29355D"}}>
                  {overall==="legend"?"Team is legendary":overall==="green"?"Team is winning":overall==="yellow"?"Team needs attention":"Team has urgent issues"}
                </div>
                <div style={{fontSize:13,color:"#808080"}}>{visibleCSMs.length} CSMs · Live signals</div>
              </div>
            </div>
            <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
              {ts.map(t=>(
                <div key={t.key} style={{padding:"8px 12px",borderRadius:8,background:scoreBg(t.score),
                  border:"0.5px solid "+scoreColor(t.score)+"44",minWidth:100}}>
                  <div style={{fontSize:13,fontWeight:600,color:scoreColor(t.score)}}>{scoreDot(t.score)} {t.label}</div>
                  <div style={{fontSize:12,color:"#808080",marginTop:2}}>{t.summary}</div>
                </div>
              ))}
            </div>
          </div>
        );
      })()}

      {/* CSM tiles (coach view) or single CSM detail */}
      {!filterCSM&&visibleCSMs.length>1
        ? <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))",gap:12}}>
            {visibleCSMs.filter(csm=>{
              if (scoreFilter==="all") return true;
              if (scoreFilter==="legend") return isLegend(csm);
              const sigs = buildSignals(csm);
              const ov = worstScore(sigs.map(s=>s.score).filter(s=>s!=="gray"));
              return ov===scoreFilter && !isLegend(csm);
            }).map(csm=>{
              const sigs = buildSignals(csm);
              const leg = isLegend(csm);
              const overall = leg ? "legend" : worstScore(sigs.map(s=>s.score).filter(s=>s!=="gray"));
              const isExp = expanded===csm.name;
              const reds   = sigs.filter(s=>s.score==="red").length;
              const yellows= sigs.filter(s=>s.score==="yellow").length;
              return (
                <div key={csm.name}>
                  <div onClick={()=>setExpanded(isExp?null:csm.name)}
                    style={{...S.card,cursor:"pointer",
                      borderLeft:"4px solid "+scoreColor(overall),
                      background:overall==="legend"?"rgba(124,58,237,.04)":isExp?"rgba(41,53,93,.03)":"#fff",
                      transition:"all .15s"}}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10}}>
                      <div style={{fontWeight:600,fontSize:13,color:"#29355D"}}>{dispName(csm.name)}</div>
                      <div style={{fontSize:18}}>{scoreDot(overall)}</div>
                    </div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:8}}>
                      {sigs.filter(s=>s.score!=="gray").map(s=>(
                        <span key={s.key} style={{fontSize:12,padding:"2px 7px",borderRadius:20,
                          background:scoreBg(s.score),color:scoreColor(s.score),fontWeight:500}}>
                          {s.label}
                        </span>
                      ))}
                    </div>
                    <div style={{fontSize:13,color:"#808080"}}>
                      {reds>0&&<span style={{color:"#dc2626",fontWeight:500}}>{reds} urgent</span>}
                      {reds>0&&yellows>0&&" · "}
                      {yellows>0&&<span style={{color:"#d97706"}}>{yellows} needs attention</span>}
                      {reds===0&&yellows===0&&<span style={{color:"#16a34a"}}>All green ✓</span>}
                    </div>
                    <div style={{fontSize:12,color:"#5378FC",marginTop:6}}>{isExp?"▲ Collapse":"▼ Expand"}</div>
                  </div>
                  {/* Inline expansion */}
                  {isExp&&<div style={{background:"#F4F6FB",borderRadius:"0 0 12px 12px",padding:16,marginTop:-8,
                    border:"0.5px solid rgba(41,53,93,.08)",borderTop:"none"}}>
                    {sigs.filter(s=>s.score!=="gray").map(s=>(
                      <div key={s.key} style={{marginBottom:12}}>
                        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
                          <span style={{fontSize:16}}>{scoreDot(s.score)}</span>
                          <span style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{s.label}</span>
                          <span style={{fontSize:13,color:"#808080"}}>{s.value}</span>
                        </div>
                        {(s.detail||[]).map((d,i)=>(
                          <div key={i} style={{display:"flex",alignItems:"center",gap:6,padding:"4px 0 4px 24px",
                            borderBottom:"0.5px solid rgba(41,53,93,.06)"}}>
                            <span style={{fontSize:13,color:scoreColor(d.score),flexShrink:0}}>{scoreEmoji(d.score)}</span>
                            <span style={{fontSize:13,fontWeight:500,color:"#29355D"}}>{d.name}</span>
                            {d.note&&<span style={{fontSize:12,color:"#808080",marginLeft:"auto"}}>{d.note}</span>}
                          </div>
                        ))}
                      </div>
                    ))}
                  </div>}
                </div>
              );
            })}
          </div>
        : /* Single CSM full detail view */
          visibleCSMs.length>0&&(()=>{
            const csm = visibleCSMs[0];
            const sigs = buildSignals(csm);
            const leg = isLegend(csm);
            const overall = leg ? "legend" : worstScore(sigs.map(s=>s.score).filter(s=>s!=="gray"));
            const scoreImg = overall==="legend"?imgLegend:overall==="green"?imgCrushingIt:overall==="yellow"?imgAlmostThere:imgNeedsLove;
            const scoreMsg = overall==="legend"?"Leave some wins for the rest of us":overall==="green"?"Strong performance this period":overall==="yellow"?"Some areas need attention":"Immediate attention needed";

            // Build coaching notes
            const goodNotes = [], coachNotes = [];
            sigs.forEach(s => {
              if (s.score==="green"||s.score==="legend") {
                if (s.key==="rev"&&csm.rev>0)     goodNotes.push("Revenue added this period — "+fd(csm.rev)+" MRR");
                if (s.key==="cad"&&csm.dueCount>0) goodNotes.push("All cadence tasks completed on time");
                if (s.key==="calls")               goodNotes.push("Call no-show rate on target");
                if (s.key==="qa")                  goodNotes.push("QA scores above goal — "+s.value);
                if (s.key==="ret"&&csm.bobRet>=0.95) goodNotes.push("Exceptional retention at "+pp(csm.bobRet));
              }
              if (s.score==="red"||s.score==="yellow") {
                if (s.key==="cad"&&csm.overdueCount>0)    coachNotes.push(csm.overdueCount+" overdue cadence task"+(csm.overdueCount>1?"s":"")+" — review account engagement");
                if (s.key==="cad"&&(skippedCSMs.find(sk=>sk.name===csm.name)?.skippedCount||0)>0) {
                  const sk = skippedCSMs.find(s=>s.name===csm.name);
                  coachNotes.push(sk.skippedCount+" skipped cadence"+(sk.skippedFourthCount>0?" (includes 4th reschedule — escalate)":""));
                }
                if (s.key==="ret"&&csm.bobRet<0.91)       coachNotes.push("Retention below 91% goal at "+pp(csm.bobRet)+" — review billing changes");
                if (s.key==="calls") {
                  const csmCallKey=Object.keys(callData).find(k=>norm(k)===csm.name||k===csm.name);
                  if (csmCallKey) {
                    let ns=0; Object.values(callData[csmCallKey]||{}).forEach(w=>Object.values(w).forEach(d=>ns+=d.noShow));
                    if (ns>0) coachNotes.push(ns+" no-show call"+(ns>1?"s":"")+" this period — discuss follow-up process");
                  }
                }
                if (s.key==="qa")                          coachNotes.push("QA below goal — focus areas: "+(s.detail||[]).filter(d=>d.score==="red").map(d=>d.name).slice(0,3).join(", "));
                if (s.key==="rev"&&csm.rev===0)            coachNotes.push("No revenue submitted this period — review pipeline");
              }
            });
            // Cross-ref notes
            const xref = sigs.find(s=>s.key==="xref");
            if (xref) (xref.detail||[]).filter(d=>d.score==="red").forEach(d=>coachNotes.push(d.name+": "+d.note));

            return (
              <div>
                {/* Score image banner */}
                <div style={{marginBottom:16,borderRadius:12,overflow:"hidden",position:"relative"}}>
                  <img src={scoreImg} alt={overall}
                    style={{width:"100%",height:"auto",maxHeight:160,objectFit:"contain",objectPosition:"center",display:"block",background:overall==="legend"?"#3b1f6e":overall==="green"?"#d1fae5":overall==="yellow"?"#fef9c3":"#fee2e2"}}/>
                  <div style={{position:"absolute",bottom:0,left:0,right:0,background:"linear-gradient(transparent,rgba(0,0,0,.5))",
                    padding:"8px 16px",display:"flex",alignItems:"center",gap:10}}>
                    <div style={{fontSize:14,fontWeight:700,color:"#fff",textShadow:"0 1px 3px rgba(0,0,0,.5)"}}>{dispName(csm.name)}</div>
                    <div style={{fontSize:13,color:"rgba(255,255,255,.85)",textShadow:"0 1px 3px rgba(0,0,0,.5)"}}>{scoreMsg}</div>
                  </div>
                </div>

                {/* Coaching notes */}
                {(goodNotes.length>0||coachNotes.length>0)&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:16}}>
                  {goodNotes.length>0&&<div style={{background:"rgba(22,163,74,.06)",borderRadius:10,padding:"12px 14px",
                    border:"0.5px solid rgba(22,163,74,.2)"}}>
                    <div style={{fontSize:13,fontWeight:700,color:"#166534",textTransform:"uppercase",marginBottom:8,letterSpacing:".04em"}}>✓ What's Working</div>
                    {goodNotes.map((n,i)=><div key={i} style={{fontSize:12,color:"#166534",padding:"3px 0",borderBottom:i<goodNotes.length-1?"0.5px solid rgba(22,163,74,.1)":"none"}}>{n}</div>)}
                  </div>}
                  {coachNotes.length>0&&<div style={{background:"rgba(220,38,38,.06)",borderRadius:10,padding:"12px 14px",
                    border:"0.5px solid rgba(220,38,38,.2)"}}>
                    <div style={{fontSize:13,fontWeight:700,color:"#991b1b",textTransform:"uppercase",marginBottom:8,letterSpacing:".04em"}}>⚡ Coaching Focus</div>
                    {coachNotes.map((n,i)=><div key={i} style={{fontSize:12,color:"#991b1b",padding:"3px 0",borderBottom:i<coachNotes.length-1?"0.5px solid rgba(220,38,38,.1)":"none"}}>{n}</div>)}
                  </div>}
                </div>}
                {/* BOB Summary Card — use bobRaw directly for accuracy */}
                {(()=>{
                  // Prefer bobRaw.bob (live sheet) over buildCSMs data (may use stale BOB_CSMS)
                  const liveKey = bobRaw&&bobRaw.bob ? Object.keys(bobRaw.bob).find(k=>norm(k)===csm.name||k===csm.name) : null;
                  const liveBob = liveKey ? bobRaw.bob[liveKey] : null;
                  const rawBoq = liveBob ? liveBob.boq : csm.bobBoq;
                  const rawLcm = liveBob ? liveBob.lcm : csm.bobLcm;
                  const rawNet = liveBob ? liveBob.net : csm.bobNet;
                  if (!rawBoq || rawBoq===0) return null;
                  const adjKey = bobAdj ? Object.keys(bobAdj).find(k=>norm(k)===csm.name||k===csm.name) : null;
                  const lcmDelta = adjKey ? bobAdj[adjKey].lcmDelta : 0;
                  const adjLcm = (rawLcm||0) + lcmDelta;
                  const adjNet = (rawNet||0) + lcmDelta;
                  const adjRet = rawBoq>0 ? adjLcm/rawBoq : null;
                  const csm_bobBoq = rawBoq;
                  return <div style={{...S.card,marginBottom:12,borderLeft:"3px solid "+(adjRet!=null?(adjRet>=0.91?"#16a34a":adjRet>=0.88?"#d97706":"#dc2626"):"#808080")}}>
                  <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:10}}>📊 Book of Business — This Quarter</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10,marginBottom:csm.churnedAccts?.length>0?12:0}}>
                    {[
                      {l:"BOQ",         v:fd(csm_bobBoq), col:"#29355D"},
                      {l:"Current",     v:fd(adjLcm),     col:"#5378FC"},
                      {l:"Net Change",  v:fd(adjNet),     col:adjNet>=0?"#16a34a":"#dc2626"},
                      {l:"Retention",   v:adjRet!=null?pp(adjRet):"—", col:adjRet>=0.91?"#16a34a":adjRet>=0.88?"#d97706":"#dc2626"},
                    ].map(t=>(
                      <div key={t.l} style={{background:"#F4F6FB",borderRadius:8,padding:"10px 12px",textAlign:"center"}}>
                        <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>{t.l}</div>
                        <div style={{fontSize:16,fontWeight:700,color:t.col}}>{t.v}</div>
                      </div>
                    ))}
                  </div>
                  {/* Churned count summary only — no account details on digest */}
                  {csm.churnedAccts?.length>0&&<div style={{marginTop:8,fontSize:12,color:"#991b1b",fontWeight:500}}>
                    {csm.churnedAccts.length} churned account{csm.churnedAccts.length>1?"s":""} this quarter
                  </div>}
                </div>;
                })()}

                {sigs.filter(s=>s.score!=="gray").map(s=>(
                  <div key={s.key} style={{...S.card,marginBottom:12,borderLeft:"3px solid "+scoreColor(s.score)}}>
                    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:(s.detail&&s.detail.length>0)?10:0}}>
                      <span style={{fontSize:18}}>{scoreDot(s.score)}</span>
                      <span style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{s.label}</span>
                      <span style={{fontSize:12,color:"#808080",marginLeft:4}}>{s.value}</span>
                    </div>
                    {(s.detail||[]).map((d,i)=>(
                      <div key={i} style={{display:"flex",alignItems:"center",gap:8,padding:"6px 0",
                        borderBottom:"0.5px solid rgba(41,53,93,.06)",opacity:d.isTrend?0.8:1}}>
                        <span style={{fontSize:12,color:d.isTrend?"#5378FC":scoreColor(d.score),flexShrink:0,width:16}}>{d.isTrend?"📈":scoreEmoji(d.score)}</span>
                        <span style={{fontSize:12,fontWeight:d.isTrend?400:500,color:d.isTrend?"#5378FC":"#29355D",flex:1,fontStyle:d.isTrend?"italic":"normal"}}>{d.name}</span>
                        {d.note&&<span style={{fontSize:13,color:d.isTrend?"#5378FC":"#808080",textAlign:"right"}}>{d.note}</span>}
                      </div>
                    ))}
                  </div>
                ))}
              </div>
            );
          })()
      }
    </div>
  );
}

// Integrations that should be counted as one thing on the Revenue tab. The first matching rule wins and the
// label is what shows in the lists. To lump more together, add a [pattern, "Label"] line here.
const INTEGRATION_GROUPS = [
  [/social\s+(posts?|content)/i,        "Thryv Social Posts"],   // Thryv Social Posts + Thryv Generated Social Content
  [/additional\s+cent(er|re)s?/i,       "Additional Center Sold"],
  [/growth\s+packages?/i,               "Growth Package"],
  [/domain.*mail|mail.*domain/i,         "Domain Based Email"],
  [/web\s*chat/i,                       "Webchat"],              // Webchat + Command Center Webchat
];
function groupIntegration(name) {
  const n = String(name||"").trim();
  if (!n) return "";
  for (const [re,label] of INTEGRATION_GROUPS) if (re.test(n)) return label;
  return n;
}

// Sortable list used by the Revenue tab integration panels (MRR / One-Time / Non-Revenue).
// rows: [{name, count, amount}] — click a column label to sort by name, qty or $; click again to flip.
function IntegrationListPanel({title, rows, color, showAmount, emptyText, cardStyle, secTitle, colorFor}) {
  const [sort, setSort] = useState({col: showAmount ? "amount" : "count", dir:"desc"});
  const sorted = [...rows].sort((a,b)=>{
    let c = sort.col==="name" ? a.name.localeCompare(b.name,undefined,{sensitivity:"base"}) : (a[sort.col]-b[sort.col]);
    if (c===0) c = a.name.localeCompare(b.name,undefined,{sensitivity:"base"});
    return sort.dir==="asc" ? c : -c;
  });
  const barKey = showAmount ? "amount" : "count";
  const maxBar = rows.reduce((m,r)=>Math.max(m,r[barKey]),0) || 1;
  const totalQty = rows.reduce((t,r)=>t+r.count,0);
  const totalAmt = rows.reduce((t,r)=>t+r.amount,0);
  const hd = (col,label,align,width) => {
    const on = sort.col===col;
    return (
      <span onClick={()=>setSort(s=>({col, dir: s.col===col ? (s.dir==="desc"?"asc":"desc") : (col==="name"?"asc":"desc")}))}
        style={{width,flex:width?undefined:1,textAlign:align,cursor:"pointer",userSelect:"none",flexShrink:width?0:1,fontSize:11,textTransform:"uppercase",fontWeight:500,color:on?"#FF5000":"#808080",whiteSpace:"nowrap"}}>
        {label}{on?(sort.dir==="desc"?" ▼":" ▲"):<span style={{color:"#ccc",fontSize:9}}> ↕</span>}
      </span>
    );
  };
  return (
    <div style={cardStyle}>
      <div style={secTitle}>{title}</div>
      {rows.length===0 ? <div style={{color:"#808080",fontSize:12}}>{emptyText}</div> : <>
        <div style={{display:"flex",alignItems:"center",gap:8,paddingBottom:6,marginBottom:6,borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
          <span style={{width:16,flexShrink:0}}/>
          {hd("name","Name","left")}
          <span style={{width:80,flexShrink:0}}/>
          {hd("count","Qty","right",showAmount?28:40)}
          {showAmount && hd("amount","$","right",55)}
        </div>
        <div style={{maxHeight:420,overflowY:"auto",paddingRight:2}}>
          {sorted.map((r,i)=>(
            <div key={r.name} style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}>
              <span style={{width:16,fontSize:13,color:"#808080",flexShrink:0}}>{i+1}.</span>
              <span style={{flex:1,fontSize:12,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}} title={r.name}>{r.name}</span>
              <div style={{width:80,height:5,background:"#ECEEF1",borderRadius:3,overflow:"hidden",flexShrink:0}}>
                <div style={{height:"100%",background:(colorFor&&colorFor(r.name))||color,opacity:.75,borderRadius:3,width:(r[barKey]/maxBar*100).toFixed(1)+"%"}}/>
              </div>
              <span style={{width:showAmount?28:40,fontSize:13,color:showAmount?"#808080":((colorFor&&colorFor(r.name))||"#29355D"),fontWeight:showAmount?400:600,textAlign:"right",flexShrink:0}}>{r.count}</span>
              {showAmount && <span style={{width:55,fontSize:13,fontWeight:500,color,textAlign:"right",flexShrink:0}}>{fk(r.amount)}</span>}
            </div>
          ))}
        </div>
        <div style={{height:"0.5px",background:"rgba(41,53,93,.08)",margin:"8px 0"}}/>
        <div style={{display:"flex",justifyContent:"space-between",fontSize:12}}>
          <span style={{color:"#808080"}}>Total</span>
          <span style={{fontWeight:500,color:"#29355D"}}>{totalQty} {showAmount?"· "+fk(totalAmt):"integrations"}</span>
        </div>
      </>}
    </div>
  );
}

// ── REVENUE VIEW ────────────────────────────────────────────────────────────
function RevenueView({rawRev, csms, filterCoach, filterCSM, managerCoaches, newRevDiag=null}) {
  const [lbSort, setLbSort] = useState({col:"total", dir:"desc"});
  const [regionFilter, setRegionFilter] = useState("all");
  // Multi-select: [] = all time, ["ytd"] = year to date, otherwise any set of quarters (e.g. Q1 + Q2 + Q3).
  const [quarterSel, setQuarterSel] = useState([]);
  const qSortKey = q => { const m = String(q).match(/Q(\d)\D*(\d{4})/i); return m ? (+m[2])*10+(+m[1]) : Infinity; };
  const availableQuarters = [...new Set((rawRev||[]).map(r=>(r["Quarter for Consideration"]||r["Quarter"]||"").trim()).filter(Boolean))].sort((a,b)=>qSortKey(a)-qSortKey(b)||a.localeCompare(b));
  const currentYear = new Date().getFullYear();
  const inQuarterFilter = (qtr) => {
    if (quarterSel.length === 0) return true;
    if (quarterSel.includes("ytd")) return qtr.includes(String(currentYear));
    return quarterSel.includes(qtr);
  };
  const toggleQuarter = q => setQuarterSel(sel => {
    const base = sel.filter(x=>x!=="ytd");
    return base.includes(q) ? base.filter(x=>x!==q) : [...base,q];
  });


  // Parse raw rows into enriched objects
  const rows = (rawRev||[]).map(r => {
    const csm  = norm(r["CSM Name"]||r["csm_name"]||"");
    const team = r["CSM Team!"]||r["CSM Team! "]||r["team"]||"";
    const tier = r["CSM Tier"]||r["csm_tier"]||"";
    const mrr  = parseFloat(String(r["MRR $ Added"]||r["MRR $"]||r["MRR"]||0).replace(/[$,]/g,""))||0;
    const otr  = parseFloat(String(r["OTR $ Added"]||r["OTR $"]||r["OTR"]||0).replace(/[$,]/g,""))||0;
    // Computed directly from mrr + otr rather than trusting "Total Revenue
    // Added" — that derived column can be left blank on a submission even
    // when OTR/MRR are correctly filled in, silently dropping real revenue.
    const tot  = mrr + otr;
    const nr   = groupIntegration(r["Non-Revenue Integrations"]);
    const mrrInt = groupIntegration(r["MRR Integration"]);
    // Confirmed against the live sheet: "One-Time Revenue Integrations" (column L)
    const otrInt = groupIntegration(r["One-Time Revenue Integrations"]||r["OTR Integration"]);
    const biz  = (r["Business Name"]||"").trim();
    const type = (r["Type of Integration"]||"").trim();
    const qtr  = (r["Quarter for Consideration"]||r["Quarter"]||"").trim();
    const i    = lk(csm);
    return {csm, team: (i&&i.t)||team, tier:(i&&i.r)||tier, region:region(csm)||"", mrr, otr, tot, nr, mrrInt, otrInt, biz, type, qtr, former: !isValidCSM(csm) && !!FORMER_CSM_REVENUE[csm]};
  }).filter(r=>r.csm && (isValidCSM(r.csm) || r.former));

  // Apply manager + coach + CSM + region + quarter filter
  const filtered = rows.filter(r=>{
    if (r.former) return false;                       // former CSMs only feed the total cards, never the details
    if (!inQuarterFilter(r.qtr)) return false;
    const i = lk(r.csm);
    if (managerCoaches && !managerCoaches.includes(i&&i.c)) return false;
    if (filterCoach && !(i&&i.c===filterCoach)) return false;
    if (filterCSM && r.csm !== filterCSM) return false;
    if (regionFilter!=="all" && r.region!==regionFilter) return false;
    return true;
  });

  // Same as `filtered` but ignores the region click-filter — used by panels that must
  // always show all 3 regions side by side (Revenue by Region, Top 3 by Region), so
  // clicking one region dims the others instead of zeroing them out.
  const filteredAllRegions = rows.filter(r=>{
    if (r.former) return false;
    if (!inQuarterFilter(r.qtr)) return false;
    const i = lk(r.csm);
    if (managerCoaches && !managerCoaches.includes(i&&i.c)) return false;
    if (filterCoach && !(i&&i.c===filterCoach)) return false;
    if (filterCSM && r.csm !== filterCSM) return false;
    return true;
  });

  // ── Totals ────────────────────────────────────────────────────────────────
  // Former CSMs' submissions are added to the TOTAL cards only (same quarter filter; and only when the view isn't
  // narrowed to a CSM, a region, or another coach's team).
  const formerRows = rows.filter(r => {
    if (!r.former || !inQuarterFilter(r.qtr)) return false;
    const coach = FORMER_CSM_REVENUE[r.csm];
    if (filterCSM || regionFilter!=="all") return false;
    if (managerCoaches && !managerCoaches.includes(coach)) return false;
    if (filterCoach && filterCoach!==coach) return false;
    return true;
  });
  const totalMRR  = filtered.reduce((s,r)=>s+r.mrr,0) + formerRows.reduce((s,r)=>s+r.mrr,0);
  const totalOTR  = filtered.reduce((s,r)=>s+r.otr,0) + formerRows.reduce((s,r)=>s+r.otr,0);
  const totalRev  = filtered.reduce((s,r)=>s+r.tot,0) + formerRows.reduce((s,r)=>s+r.tot,0);
  const totalSubs = filtered.length + formerRows.length;
  const nonRevSubs = filtered.filter(r=>r.type==="Non-Revenue").length + formerRows.filter(r=>r.type==="Non-Revenue").length;
  const mrrSubs   = filtered.filter(r=>r.type==="Monthly Recurring Revenue").length + formerRows.filter(r=>r.type==="Monthly Recurring Revenue").length;
  const otrSubs   = filtered.filter(r=>r.type==="One-Time Revenue").length + formerRows.filter(r=>r.type==="One-Time Revenue").length;
  const activeCsms = new Set(filtered.filter(r=>r.tot>0||r.nr).map(r=>r.csm)).size;

  // ── By team ───────────────────────────────────────────────────────────────
  const byTeam = {};
  filtered.forEach(r=>{
    if(!r.team) return;
    if(!byTeam[r.team]) byTeam[r.team]={mrr:0,otr:0,total:0,subs:0};
    byTeam[r.team].mrr+=r.mrr; byTeam[r.team].otr+=r.otr;
    byTeam[r.team].total+=r.tot; byTeam[r.team].subs++;
  });
  const teamRows = Object.entries(byTeam).sort((a,b)=>b[1].total-a[1].total);
  const maxTeamRev = teamRows[0]?teamRows[0][1].total:1;

  // ── By tier ───────────────────────────────────────────────────────────────
  const byTier = {};
  filtered.forEach(r=>{
    if(!r.tier) return;
    if(!byTier[r.tier]) byTier[r.tier]={mrr:0,otr:0,total:0,subs:0};
    byTier[r.tier].mrr+=r.mrr; byTier[r.tier].otr+=r.otr;
    byTier[r.tier].total+=r.tot; byTier[r.tier].subs++;
  });
  const tierOrder = ["CSMI","CSMII","CSMIII","SSMI","SSMII"];
  const tierLabel = {"CSMI":"CSM 1","CSMII":"CSM 2","CSMIII":"CSM 3","SSMI":"SSM 1","SSMII":"SSM 2"};

  // ── Top MRR integration types ─────────────────────────────────────────────
  const mrrTypes = {};
  filtered.filter(r=>r.mrr>0).forEach(r=>{
    const k = r.mrrInt||"Unspecified";
    if(!mrrTypes[k]) mrrTypes[k]={count:0,amount:0};
    mrrTypes[k].count++; mrrTypes[k].amount+=r.mrr;
  });
  const mrrTypeRows = Object.entries(mrrTypes).sort((a,b)=>b[1].amount-a[1].amount);
  const maxMrrAmt = mrrTypeRows[0]?mrrTypeRows[0][1].amount:1;

  // ── Top OTR (one-time revenue) integration types ─────────────────────────
  const otrTypes = {};
  filtered.filter(r=>r.otr>0).forEach(r=>{
    const k = r.otrInt||"Unspecified";
    if(!otrTypes[k]) otrTypes[k]={count:0,amount:0};
    otrTypes[k].count++; otrTypes[k].amount+=r.otr;
  });
  const otrTypeRows = Object.entries(otrTypes).sort((a,b)=>b[1].amount-a[1].amount);
  const maxOtrAmt = otrTypeRows[0]?otrTypeRows[0][1].amount:1;

  // ── Non-revenue types ─────────────────────────────────────────────────────
  const nrTypes = {};
  filtered.filter(r=>r.nr).forEach(r=>{
    if(!nrTypes[r.nr]) nrTypes[r.nr]=0;
    nrTypes[r.nr]++;
  });
  const NR_COLORS = {
    "Yelp Request a Quote":    "#E31C24",
    "Tracking Line Provisioned":"#4A5D8C",
    "Demo Booked":             "#16a34a",
    "ThryvPay":                "#FF5000",
    "Webchat":                 "#5378FC",
  };

  // ── Integration type donut data ───────────────────────────────────────────
  const donutData = [
    {label:"MRR",    val:mrrSubs,   col:"#FF5000"},
    {label:"OTR",    val:otrSubs,   col:"#5378FC"},
    {label:"Non-Rev",val:nonRevSubs,col:"#ECEEF1"},
  ];
  const donutTotal = donutData.reduce((s,d)=>s+d.val,0)||1;
  // Build SVG donut arcs
  function donutArcs(data, total, cx, cy, r, stroke) {
    let angle = -Math.PI/2;
    return data.map(d=>{
      const slice = (d.val/total)*2*Math.PI;
      const x1=cx+r*Math.cos(angle), y1=cy+r*Math.sin(angle);
      angle+=slice;
      const x2=cx+r*Math.cos(angle), y2=cy+r*Math.sin(angle);
      const large=slice>Math.PI?1:0;
      return {path:`M${cx},${cy} L${x1.toFixed(1)},${y1.toFixed(1)} A${r},${r} 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z`, col:d.col, label:d.label, val:d.val};
    });
  }
  const arcs = donutArcs(donutData, donutTotal, 65, 65, 55, 8);

  // ── CSM leaderboard ───────────────────────────────────────────────────────
  const byCsm = {};
  filtered.forEach(r=>{
    if(!r.csm) return;
    if(!byCsm[r.csm]) byCsm[r.csm]={csm:r.csm,team:r.team,tier:r.tier,region:r.region,mrr:0,otr:0,total:0,subs:0,revPerSub:0};
    byCsm[r.csm].mrr+=r.mrr; byCsm[r.csm].otr+=r.otr;
    byCsm[r.csm].total+=r.tot; byCsm[r.csm].subs++;
  });
  Object.values(byCsm).forEach(c=>{ c.revPerSub = c.subs>0?c.total/c.subs:0; });
  const lbRows = Object.values(byCsm).sort((a,b)=>{
    const av=a[lbSort.col]||0, bv=b[lbSort.col]||0;
    return lbSort.dir==="desc"?bv-av:av-bv;
  });
  const [showAllLb, setShowAllLb] = useState(false);
  const visibleLb = showAllLb ? lbRows : lbRows.slice(0,15);
  const medals=["🥇","🥈","🥉"];
  const thS = {fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 0 8px",textAlign:"left",borderBottom:"0.5px solid rgba(41,53,93,.08)",cursor:"pointer",whiteSpace:"nowrap"};
  const thRS = {...thS, textAlign:"right"};
  const tdS = {padding:"9px 8px 9px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontSize:12};
  const tdRS = {...tdS, textAlign:"right"};
  function thSort(col,lbl) {
    return <th style={{...thRS,color:lbSort.col===col?"#FF5000":"#808080"}}
      onClick={()=>setLbSort(s=>({col,dir:s.col===col&&s.dir==="desc"?"asc":"desc"}))}>
      {lbl}{lbSort.col===col?(lbSort.dir==="desc"?" ▼":" ▲"):<span style={{color:"#ccc",fontSize:9}}> ↕</span>}
    </th>;
  }

  const cardStyle = {background:"#fff",border:"0.5px solid rgba(41,53,93,.09)",borderRadius:12,padding:16};
  const secTitle = {fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:12};

  // ── Export CSV ────────────────────────────────────────────────────────────
  const exportRevCSV = () => {
    const headers = ["CSM","Team","Region","Quarter","Business Name","Type","MRR Added","OTR Added","Total Revenue","Non-Revenue Integration"];
    const csvRows = filtered.map(r => [
      dispName(r.csm), r.team, r.region, r.qtr, r.biz, r.type||r.nr||"",
      r.mrr>0?r.mrr.toFixed(2):"",
      r.otr>0?r.otr.toFixed(2):"",
      r.tot>0?r.tot.toFixed(2):"",
      r.nr||""
    ]);
    const csv = [headers, ...csvRows].map(row => row.map(v => `"${String(v||"").replace(/"/g,'""')}"`).join(",")).join("\n");
    const a = document.createElement("a");
    a.href = "data:text/csv;charset=utf-8," + encodeURIComponent(csv);
    a.download = `revenue_submissions_${quarterSel.length?quarterSel.join("+").replace(/\s+/g,""):"all"}_${new Date().toISOString().slice(0,10)}.csv`;
    a.click();
  };

  return (
    <div>
      {/* ── Quarter filter bar ── */}
      <div style={{display:"flex",alignItems:"center",gap:6,marginBottom:16,flexWrap:"wrap"}}>
        <span style={{fontSize:13,fontWeight:600,color:"#808080",textTransform:"uppercase",letterSpacing:".05em",marginRight:4}}>Quarter:</span>
        {[["all","All time"], ["ytd","YTD "+new Date().getFullYear()], ...availableQuarters.map(q=>[q,q])].map(([v,l])=>{
          const on = v==="all" ? quarterSel.length===0 : quarterSel.includes(v);
          return (
          <button key={v} onClick={()=>v==="all"?setQuarterSel([]):v==="ytd"?setQuarterSel(sel=>sel.includes("ytd")?[]:["ytd"]):toggleQuarter(v)}
            style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid "+(on?"#29355D":"rgba(41,53,93,.15)"),
              background:on?"#29355D":"#fff",color:on?"#fff":"#808080",
              fontSize:13,fontWeight:500,cursor:"pointer",transition:"all .15s"}}>
            {l}
          </button>
          );
        })}
        {quarterSel.length>0&&<span style={{fontSize:13,color:"#808080",marginLeft:4}}>
          · {quarterSel.length>1?"combining "+quarterSel.length+" quarters, ":""}filtering revenue rows by "Quarter for Consideration" · click more quarters to add or remove
        </span>}
        <button onClick={exportRevCSV}
          style={{marginLeft:"auto",padding:"5px 16px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",
            background:"#29355D",color:"#fff",fontSize:13,fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}>
          ↓ Export CSV ({filtered.length} rows)
        </button>
      </div>

      {/* ── Data health: is the New Revenue sheet coming through? ── */}
      {newRevDiag && (() => {
        const d = newRevDiag;
        const bad = d.rows===0 || d.usable===0;
        const skipped = d.rows - d.usable;
        return (
          <div style={{fontSize:12,color:bad?"#92400e":"#808080",background:bad?"rgba(217,119,6,.08)":"rgba(41,53,93,.04)",borderRadius:8,padding:"7px 12px",marginBottom:14,lineHeight:1.55}}>
            <b>New Revenue sheet:</b> {d.rows} row{d.rows===1?"":"s"} loaded · {d.usable} usable
            {d.latest && <> · latest submission {d.latest}</>}
            {d.rows===0 && <> — nothing came back from the sheet. Check that the "New Revenue" tab is published to the web as CSV.</>}
            {d.rows>0 && d.usable===0 && <> — rows loaded but none could be read. Columns found: {d.headers.join(" | ")}</>}
            {d.rows>0 && d.usable>0 && skipped>0 && <> · {skipped} skipped{d.unknownTypes.length>0 && <> (unrecognized type: {d.unknownTypes.join(", ")})</>}{d.noCsm>0 && <> ({d.noCsm} with no CSM name)</>}</>}
          </div>
        );
      })()}

      {/* ── Top metric tiles ── */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:12,marginBottom:20}}>
        {[
          {l:"Total Revenue Added", v:fd(totalRev),     s:`${totalSubs} submissions shown`,    col:"#FF5000"},
          {l:"MRR Added",           v:fd(totalMRR),     s:`${Math.round(totalMRR/totalRev*100)||0}% of total · ${mrrSubs} submissions`, col:"#29355D"},
          {l:"One-Time Revenue",    v:fd(totalOTR),     s:`${otrSubs} one-time submissions`,   col:"#5378FC"},
          {l:"Submissions",         v:totalSubs,        s:`MRR ${mrrSubs} · OTR ${otrSubs} · Non-rev ${nonRevSubs}`, col:"#d97706"},
          {l:"Active CSMs",         v:activeCsms,       s:`${lbRows.filter(c=>c.total>0).length} generating revenue`, col:"#16a34a"},
        ].map(m=>(
          <div key={m.l} style={{...cardStyle,position:"relative",overflow:"hidden"}}>
            <div style={{position:"absolute",top:0,left:0,right:0,height:3,background:m.col,borderRadius:"12px 12px 0 0"}}/>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>{m.l}</div>
            <div style={{fontSize:22,fontWeight:500,color:m.col,lineHeight:1,marginBottom:3}}>{m.v}</div>
            <div style={{fontSize:13,color:"#808080"}}>{m.s}</div>
          </div>
        ))}
      </div>

      {/* ── Row 2: By team + By tier + Integration split ── */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:16,marginBottom:16}}>

        {/* Revenue by team */}
        <div style={cardStyle}>
          <div style={secTitle}>Revenue by Team</div>
          {teamRows.map(([team,d])=>{
            const coach=COACHES.find(c=>c.t===team);
            const col=TEAM_COLS[team]||"#888";
            return <div key={team} style={{marginBottom:8}}>
              <div style={{display:"flex",justifyContent:"space-between",fontSize:13,marginBottom:3}}>
                <span style={{display:"flex",alignItems:"center",gap:6}}>
                  <span style={{width:8,height:8,borderRadius:"50%",background:col,display:"inline-block",flexShrink:0}}/>
                  <span style={{fontWeight:500}}>{st(team)}</span>
                </span>
                <span style={{color:"#29355D",fontWeight:500}}>{fk(d.total)}</span>
              </div>
              <div style={{height:6,background:"#ECEEF1",borderRadius:3,overflow:"hidden"}}>
                <div style={{height:"100%",borderRadius:3,background:col,width:(d.total/maxTeamRev*100).toFixed(1)+"%"}}/>
              </div>
              <div style={{fontSize:12,color:"#808080",marginTop:2,display:"flex",gap:8}}>
                <span>MRR {fk(d.mrr)}</span>
                {d.otr>0&&<span>OTR {fk(d.otr)}</span>}
                <span>{d.subs} subs</span>
              </div>
            </div>;
          })}
        </div>

        {/* Revenue by region */}
        <div style={cardStyle}>
          <div style={secTitle}>Revenue by Region</div>
          {["DR","US","ANZ"].map(reg=>{
            const regRows = filteredAllRegions.filter(r=>r.region===reg);
            const regMRR = regRows.reduce((s,r)=>s+r.mrr,0);
            const regOTR = regRows.reduce((s,r)=>s+r.otr,0);
            const regTot = regRows.reduce((s,r)=>s+r.tot,0);
            const regSubs = regRows.length;
            const maxRegTot = Math.max(...["DR","US","ANZ"].map(r=>filteredAllRegions.filter(x=>x.region===r).reduce((s,x)=>s+x.tot,0)))||1;
            const REG_COL = {DR:"#FF5000",US:"#29355D",ANZ:"#5378FC"};
            return <div key={reg} style={{marginBottom:12,cursor:"pointer",opacity:regionFilter===reg||regionFilter==="all"?1:0.4}} onClick={()=>setRegionFilter(r=>r===reg?"all":reg)}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",fontSize:13,marginBottom:4}}>
                <span style={{display:"flex",alignItems:"center",gap:8}}>
                  <span style={{fontSize:13,fontWeight:700,color:REG_COL[reg],width:32}}>{reg}</span>
                  <span style={{fontWeight:500,color:"#29355D"}}>{regSubs} subs</span>
                  {regionFilter===reg&&<span style={{fontSize:12,padding:"1px 7px",borderRadius:20,background:REG_COL[reg],color:"#fff"}}>filtered</span>}
                </span>
                <span style={{fontWeight:600,color:REG_COL[reg]}}>{fk(regTot)}</span>
              </div>
              <div style={{height:8,background:"#ECEEF1",borderRadius:4,overflow:"hidden"}}>
                <div style={{height:"100%",borderRadius:4,background:REG_COL[reg],width:(regTot/maxRegTot*100).toFixed(1)+"%"}}/>
              </div>
              <div style={{fontSize:12,color:"#808080",marginTop:3,display:"flex",gap:10}}>
                <span>MRR {fk(regMRR)}</span>
                {regOTR>0&&<span>OTR {fk(regOTR)}</span>}
              </div>
            </div>;
          })}
          <div style={{height:"0.5px",background:"rgba(41,53,93,.08)",margin:"8px 0"}}/>
          <div style={{fontSize:13,color:"#808080",textAlign:"center"}}>Click a region to filter · click again to clear</div>
        </div>

        {/* Integration type split donut */}
        <div style={cardStyle}>
          <div style={secTitle}>Integration Type Split</div>
          <div style={{display:"flex",alignItems:"center",gap:16}}>
            <svg width={130} height={130} style={{flexShrink:0}}>
              {arcs.map((a,i)=>(
                a.val>0&&<path key={i} d={a.path} fill={a.col} stroke="#fff" strokeWidth={1.5}/>
              ))}
              <circle cx={65} cy={65} r={32} fill="#fff"/>
              <text x={65} y={61} textAnchor="middle" fontSize={11} fill="#808080">Total</text>
              <text x={65} y={77} textAnchor="middle" fontSize={14} fontWeight="500" fill="#29355D">{totalSubs}</text>
            </svg>
            <div style={{flex:1}}>
              {donutData.map(d=>(
                <div key={d.label} style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8,fontSize:12}}>
                  <span style={{display:"flex",alignItems:"center",gap:6}}>
                    <span style={{width:10,height:10,borderRadius:2,background:d.col,display:"inline-block"}}/>
                    {d.label}
                  </span>
                  <div style={{textAlign:"right"}}>
                    <div style={{fontWeight:500}}>{d.val}</div>
                    <div style={{fontSize:12,color:"#808080"}}>{Math.round(d.val/donutTotal*100)}%</div>
                  </div>
                </div>
              ))}
              <div style={{height:"0.5px",background:"rgba(41,53,93,.08)",margin:"8px 0"}}/>
              <div style={{fontSize:13,color:"#808080"}}>
                <div style={{display:"flex",justifyContent:"space-between"}}><span>MRR value</span><span style={{fontWeight:500,color:"#FF5000"}}>{fk(totalMRR)}</span></div>
                <div style={{display:"flex",justifyContent:"space-between",marginTop:3}}><span>OTR value</span><span style={{fontWeight:500,color:"#5378FC"}}>{fk(totalOTR)}</span></div>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* ── Top 3 by Region spotlight ── */}
      {regionFilter==="all"&&<div style={{...cardStyle,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16}}>
          <div style={secTitle}>Top 3 Revenue — By Region</div>
          <div style={{fontSize:13,color:"#808080"}}>Click a region card to filter the full dashboard</div>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:16}}>
          {["DR","US","ANZ"].map(reg=>{
            const REG_COL={DR:"#FF5000",US:"#29355D",ANZ:"#5378FC"};
            const REG_LABEL={DR:"Dominican Republic","US":"United States","ANZ":"Australia & NZ"};
            const regCsms = {};
            filteredAllRegions.filter(r=>r.region===reg).forEach(r=>{
              if(!regCsms[r.csm]) regCsms[r.csm]={csm:r.csm,total:0,mrr:0,otr:0,subs:0};
              regCsms[r.csm].total+=r.tot; regCsms[r.csm].mrr+=r.mrr;
              regCsms[r.csm].otr+=r.otr; regCsms[r.csm].subs++;
            });
            const top3 = Object.values(regCsms).sort((a,b)=>b.total-a.total).slice(0,3);
            const medals=["🥇","🥈","🥉"];
            return <div key={reg} style={{background:"#F4F6FB",borderRadius:10,padding:16,borderTop:`3px solid ${REG_COL[reg]}`}}>
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
                <div>
                  <span style={{fontSize:18,fontWeight:700,color:REG_COL[reg],marginRight:8}}>{reg}</span>
                  <span style={{fontSize:13,color:"#808080"}}>{REG_LABEL[reg]}</span>
                </div>
                <button onClick={()=>setRegionFilter(reg)} style={{fontSize:12,color:REG_COL[reg],background:"rgba(0,0,0,.05)",border:`0.5px solid ${REG_COL[reg]}`,borderRadius:20,padding:"2px 10px",cursor:"pointer"}}>Filter ↗</button>
              </div>
              {top3.length===0
                ? <div style={{color:"#808080",fontSize:12,fontStyle:"italic"}}>No revenue data</div>
                : top3.map((c,idx)=>(
                  <div key={c.csm} style={{display:"flex",alignItems:"center",gap:10,padding:"8px 0",borderBottom:idx<top3.length-1?"0.5px solid rgba(41,53,93,.08)":"none"}}>
                    <span style={{fontSize:18,width:24,flexShrink:0}}>{medals[idx]}</span>
                    <div style={{flex:1,minWidth:0}}>
                      <div style={{fontSize:12,fontWeight:500,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{c.csm}</div>
                      <div style={{fontSize:12,color:"#808080",marginTop:1}}>{c.subs} sub{c.subs!==1?"s":""}{c.mrr>0?" · MRR "+fk(c.mrr):""}{c.otr>0?" · OTR "+fk(c.otr):""}</div>
                    </div>
                    <div style={{fontSize:14,fontWeight:600,color:REG_COL[reg],flexShrink:0}}>{fd(c.total)}</div>
                  </div>
                ))}
            </div>;
          })}
        </div>
      </div>}

      {/* ── Row 3: Top MRR + Top OTR integrations + Non-revenue breakdown ── */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:16,marginBottom:16}}>

        <IntegrationListPanel title="Top MRR Integrations" color="#FF5000" showAmount emptyText="No MRR data" cardStyle={cardStyle} secTitle={secTitle}
          rows={mrrTypeRows.map(([name,d])=>({name,count:d.count,amount:d.amount}))}/>
        <IntegrationListPanel title="Top One-Time Revenue Integrations" color="#5378FC" showAmount emptyText="No one-time revenue data" cardStyle={cardStyle} secTitle={secTitle}
          rows={otrTypeRows.map(([name,d])=>({name,count:d.count,amount:d.amount}))}/>
        <IntegrationListPanel title="Non-Revenue Integrations" color="#29355D" emptyText="No non-revenue integrations" cardStyle={cardStyle} secTitle={secTitle}
          colorFor={n=>NR_COLORS[n]}
          rows={Object.entries(nrTypes).map(([name,count])=>({name,count,amount:0}))}/>
      </div>

      {/* ── CSM Leaderboard ── */}
      <div style={cardStyle}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
          <div style={secTitle}>CSM Leaderboard</div>
          <div style={{fontSize:13,color:"#808080"}}>{lbRows.length} CSMs</div>
        </div>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
          <thead><tr>
            <th style={{...thS,width:28}}>#</th>
            <th style={thS}>CSM</th>
            <th style={thS}>Team</th>
            <th style={thS}>Tier</th>
            <th style={thS}>Region</th>
            {thSort("subs","Subs")}
            {thSort("mrr","MRR")}
            {thSort("otr","OTR")}
            {thSort("revPerSub","Rev/Sub")}
            {thSort("total","Total Revenue")}
          </tr></thead>
          <tbody>
            {visibleLb.map((c,i)=>{
              const info=lk(c.csm)||{};
              const col=TEAM_COLS[info.t||c.team]||"#888";
              const rank = lbRows.indexOf(c);
              return <tr key={c.csm}>
                <td style={tdS}>{rank<3?medals[rank]:(rank+1)+"."}</td>
                <td style={{...tdS,fontWeight:500}}>{c.csm}</td>
                <td style={tdS}><span style={{display:"inline-block",width:6,height:6,borderRadius:"50%",background:col,marginRight:4,verticalAlign:"middle"}}/><span style={{color:"#808080"}}>{st(info.t||c.team)}</span></td>
                <td style={tdS}><span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:"#F4F6FB",color:"#29355D"}}>{tierLabel[c.tier]||c.tier||"--"}</span></td>
                <td style={tdS}>{(()=>{const rg=region(c.csm);const RC={DR:"#FF5000",US:"#29355D",ANZ:"#5378FC"};return rg?<span style={{fontSize:12,fontWeight:600,color:RC[rg]||"#808080"}}>{rg}</span>:"--";})()}</td>
                <td style={tdRS}>{c.subs}</td>
                <td style={{...tdRS,color:c.mrr>0?"#FF5000":"#808080",fontWeight:c.mrr>0?500:400}}>{c.mrr>0?fd(c.mrr):"--"}</td>
                <td style={{...tdRS,color:c.otr>0?"#5378FC":"#808080",fontWeight:c.otr>0?500:400}}>{c.otr>0?fd(c.otr):"--"}</td>
                <td style={{...tdRS,color:"#808080"}}>{c.revPerSub>0?fd(c.revPerSub):"$0"}</td>
                <td style={{...tdRS,color:c.total>0?"#29355D":"#808080",fontWeight:c.total>0?600:400}}>{c.total>0?fd(c.total):"$0.00"}</td>
              </tr>;
            })}
          </tbody>
        </table>
        {lbRows.length>15&&(
          <button onClick={()=>setShowAllLb(s=>!s)}
            style={{width:"100%",marginTop:12,padding:"8px 0",fontSize:12,fontWeight:500,color:"#FF5000",background:"rgba(255,80,0,.06)",border:"0.5px solid rgba(255,80,0,.2)",borderRadius:6,cursor:"pointer"}}>
            {showAllLb?"▲ Show less":"▼ Show all "+lbRows.length+" CSMs ↓"}
          </button>
        )}
      </div>
    </div>
  );
}

// ── BOOK OF BUSINESS VIEW ────────────────────────────────────────────────────
const BOB_GOAL = 0.91;
const BOB_GRAND = {boq:1807046.8,lcm:1644207.36,net:-162839.44,pct:0.90988};
const BOB_COACH_TOTALS = {
  "Trisha Stalnaker":{boq:284581.25,lcm:253068.5,net:-31512.75,pct:0.88926},
  "Mia O\u2019Dirling":{boq:285466.8,lcm:256071.3,net:-29395.5,pct:0.89702},
  "Kendra Morelli":{boq:274742.6,lcm:252566.4,net:-22176.2,pct:0.91928},
  "Elizabeth White":{boq:260702.25,lcm:236185.35,net:-24516.9,pct:0.90595},
  "Aaron Taylor":{boq:543976.0,lcm:497031.91,net:-46944.09,pct:0.9137},
  "Chase Boyd":{boq:157577.9,lcm:149283.9,net:-8294.0,pct:0.94736},
};
// BOB_CSMS removed — stale data. Live data comes from bobRaw (Google Sheet).

// BOB_DETAIL removed — stale data. Live detail comes from liveBobDet (Google Sheet).
const BOB_DETAIL = {};

// PRE-BUILD PREVIEW DATA — static snapshot from q3_BoB_8-25.xlsx (BoB Retention tab, joined with SF retention detail's Status field). NOT wired to a live sheet.
function BobView({filterCoach, filterCSM, managerCoaches, bobRaw, mcChurn, bcChurn, churnAlerts, onSelectCSM, liveBobDet={}, bobAdj={}, q3BobCur=[], domoBoq=[], q3Supp=[], q2DomoBoq=[], bobTab="overview", setBobTab=()=>{}, sfBobRows=[], acctCoverageByCsm={}, billingDetailRaw=[], billingBobRows=[], billingSummaryRaw=[], billingMovementRaw=[], q3FinalRows=[], keapIdcDiag=null}) {
  const [bobSubTab, setBobSubTab] = useState("current"); // "current" | "q3"
  // Newell Godwin's team has no Q2 / Q3 history in the dashboard, so hide those two tabs whenever the view is his
  // team: his own login, one of his CSMs' logins, or any filter that lands on him or his CSMs.
  const NEWELL_EMAIL = "newell.godwin@thryv.com";
  const NO_HISTORY = [NEWELL_EMAIL, "ara.dutt@thryv.com"]; // teams with no Q2 / Q3 history
  const isNewellScope = NO_HISTORY.includes(filterCoach)
    || !!(filterCSM && (() => { const i = lk(norm(filterCSM)) || lk(filterCSM); return i && NO_HISTORY.includes(i.c); })())
    || !!(managerCoaches && managerCoaches.length>0 && managerCoaches.every(c=>NO_HISTORY.includes(c)));
  const hiddenBobTab = t => isNewellScope && (t==="overview" || t==="q3final");
  const activeBobTab = hiddenBobTab(bobTab) ? "billing" : bobTab;
  const getDet = n => {
    const base = liveBobDet[n]||liveBobDet[norm(n)]||BOB_DETAIL[n]||BOB_DETAIL[norm(n)]||{};
    const adjKey = Object.keys(bobAdj).find(k=>norm(k)===n||k===n);
    if (!adjKey) return base;
    const adj = bobAdj[adjKey];
    const extraInc = adj.entries.filter(e=>e.n>0).map(e=>({...e, b:0, m:e.n, _adj:true}));
    const extraDec = adj.entries.filter(e=>e.n<0).map(e=>({...e, b:0, m:e.n, _adj:true}));
    // Adjustments are tracked separately and DON'T modify BOQ, current, or any retention math —
    // they show up as their own "Adjustment" row for visibility only, always displayed as a
    // positive tracked amount regardless of the sign entered on the submission form.
    // The adjustment credit already flows into the CSM's top-level Current MRR / retention via
    // lcmDelta. So the adjustment row here also needs m (current MRR) set to the credit amount —
    // otherwise summing account-level rows (in the expand view and CSV export) won't match the
    // top-line Ending Book / Current MRR figure, which double-counts the credit only at one level.
    const adjRows = adj.entries.map(a => ({...a, b:0, m:a.n, n:a.n, status:"adjustment", adjAmount:a.n}));
    return {
      ...base,
      i: [...(base.i||[]), ...extraInc],
      d: [...(base.d||[]), ...extraDec],
      all: [...(base.all||[]), ...adjRows],
    };
  };
  // Live sheet data when available, hardcoded fallback otherwise
  const liveCoachTotals = (bobRaw && Object.keys(bobRaw.coachTotals||{}).length > 0) ? bobRaw.coachTotals : BOB_COACH_TOTALS;
  const liveGrand       = (bobRaw && bobRaw.grand) ? bobRaw.grand : BOB_GRAND;
  // Build CSM list from live BOB data; churn derived from liveBobDet (BOQ>0, LCM=0)
  const liveCsms = (bobRaw && Object.keys(bobRaw.bob||{}).length > 0)
    ? Object.entries(bobRaw.bob).map(([name, d]) => {
        const det = getDet(name);
        const churned = det.churned || [];
        // unique account names with products for pill display
        const chmch = churned.map(a => a.name);
        const adjKey2 = Object.keys(bobAdj).find(k=>norm(k)===name||k===name);
        const lcmAdj = adjKey2 ? bobAdj[adjKey2].lcmDelta : 0;
        const adjLcm = (d.lcm||0) + lcmAdj;
        return {n:name, c:d.coach||"", boq:d.boq, lcm:adjLcm, net:(d.net||0)+lcmAdj,
          ret:d.boq>0?adjLcm/d.boq:d.ret,
          mcc:churned.length, mch:chmch, churned,
          mca:0, bcc:0, bca:0, bch:[],
          hasAdj: lcmAdj!==0, adjAmount: lcmAdj};
      }).filter(c => c.boq > 0)
    : []; // No stale fallback — show nothing when live BOB data is absent
  const [q2Sort,       setQ2Sort]       = useState({col:"retPct", dir:"asc"});
  const [q2TileFilter, setQ2TileFilter] = useState(null);
  const [q2CSMFilter,  setQ2CSMFilter]  = useState(null);
  const [q2AcctSort,   setQ2AcctSort]   = useState({col:"acct", dir:"asc"});
  // Domo Book of Business tab state — mirrors Q2/Q3 Tracking pattern
  const [domoSort,       setDomoSort]       = useState({col:"retPct", dir:"asc"});
  const [domoAcctSort,   setDomoAcctSort]   = useState({col:"acct", dir:"asc"});
  const [domoCSMFilter,  setDomoCSMFilter]  = useState(null);   // expanded CSM
  const [domoTileFilter, setDomoTileFilter] = useState(null);   // clicked tile: increase/decrease/cancelled/no_data
  const [domoExpanded, setDomoExpanded]     = useState(null);
  // SF BoB preview tab state — pre-build only, not wired to a live sheet yet
  const [sfSort,       setSfSort]       = useState({col:"retPct", dir:"asc"});
  const [billingSort,     setBillingSort]     = useState({col:"boq", dir:"desc"});
  const [billingExpanded, setBillingExpanded] = useState(null);
  const [acctSort, setAcctSort] = useState(null); // sort for the expanded account list: {col, dir}; null = Lost first, biggest movement first
  const [billingStatusFilter, setBillingStatusFilter] = useState(null);
  const [q3fSort, setQ3fSort] = useState({col:"boq", dir:"desc"});
  const [q3fExpanded, setQ3fExpanded] = useState(null);
  const [q3fAcct, setQ3fAcct] = useState(null);
  const [q3fStatus, setQ3fStatus] = useState(null);
  const [q3fSearch, setQ3fSearch] = useState("");
  const [billingStatusSort, setBillingStatusSort] = useState("net");
  const [billingStatusSortDir, setBillingStatusSortDir] = useState("desc");
  const [billingMonthlySort, setBillingMonthlySort] = useState("boq");
  const [billingMonthlySortDir, setBillingMonthlySortDir] = useState("desc");
  const [billingMonthlyExpanded, setBillingMonthlyExpanded] = useState(null);
  const [sfTileFilter, setSfTileFilter] = useState(null);
  const [sfExpanded,   setSfExpanded]   = useState(null);
  const [q2dSort,       setQ2dSort]       = useState({col:"retPct", dir:"asc"});
  const [q2dAcctSort,   setQ2dAcctSort]   = useState({col:"acct", dir:"asc"});
  const [q2dCSMFilter,  setQ2dCSMFilter]  = useState(null);
  const [q2dTileFilter, setQ2dTileFilter] = useState(null);
  const [churnModal, setChurnModal] = useState(false);
  const [bobSort, setBobSort]       = useState({col:"ret", dir:"desc"});
  const [expandedBob, setExpandedBob] = useState(null);

  const GOAL = BOB_GOAL;
  const fmt$ = n => n==null?"--":"$"+Math.abs(n).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
  const fmtP = p => p==null?"--":(p*100).toFixed(1)+"%";
  const rCol = p => p>=GOAL?"#16a34a":p>=0.85?"#d97706":"#dc2626";
  const rBg  = p => p>=GOAL?"rgba(22,163,74,.1)":p>=0.85?"rgba(217,119,6,.1)":"rgba(220,38,38,.1)";
  const rFg  = p => p>=GOAL?"#166534":p>=0.85?"#854d0e":"#991b1b";

  const filtCSMs = () => {
    let list = liveCsms.filter(c=>c.boq>0);
    if (managerCoaches||filterCoach) {
      list = list.filter(c=>{
        // 1. Try ROSTER lookup by CSM name (most reliable)
        const i = lkHist(c.n);
        if (i && i.c) {
          if (managerCoaches && !managerCoaches.includes(i.c)) return false;
          if (filterCoach && i.c !== filterCoach) return false;
          return true;
        }
        // 2. Fall back: match stored coach name to COACHES array
        //    Normalize both sides — strip smart quotes, extra spaces, case
        const normalize = s => (s||"").toLowerCase().trim()
          .replace(/[‘’‚‛′‵']/g,"'")
          .replace(/[“”„‟″‶"]/g,'"');
        const storedCoach = normalize(c.c);
        const found = COACHES.find(ch => normalize(ch.n) === storedCoach);
        const coachEmail = found ? found.e : null;
        if (managerCoaches && !managerCoaches.includes(coachEmail)) return false;
        if (filterCoach && coachEmail !== filterCoach) return false;
        return true;
      });
    }
    if (filterCSM) list = list.filter(c=>c.n===filterCSM);
    return [...list].sort((a,b)=>{
      const av=a[bobSort.col]??-999, bv=b[bobSort.col]??-999;
      return bobSort.dir==="desc"?bv-av:av-bv;
    });
  };

  const csms = filtCSMs();
  const totBoq = csms.reduce((s,c)=>s+c.boq,0);
  const totLcm = csms.reduce((s,c)=>s+(c.lcm||0),0);
  const totNet = csms.reduce((s,c)=>s+(c.net||0),0);
  const avgRet = totBoq>0 ? totLcm/totBoq : 0;
  const totChurned = csms.reduce((s,c)=>s+(c.mcc||0),0);
  const totMcc = totChurned; // kept for compat
  const totBcc = 0;

  const thS = {fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,padding:"0 8px 8px 0",textAlign:"left",borderBottom:"0.5px solid rgba(41,53,93,.08)",cursor:"pointer",whiteSpace:"nowrap"};
  const thRS= {...thS, textAlign:"right"};
  const tdS = {padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontSize:12,verticalAlign:"top"};
  const tdRS= {...tdS,textAlign:"right"};

  const thSort = (col,lbl) => (
    <th style={{...thRS,color:bobSort.col===col?"#FF5000":"#808080"}}
      onClick={()=>setBobSort(s=>({col,dir:s.col===col&&s.dir==="desc"?"asc":"desc"}))}>
      {lbl}{bobSort.col===col?(bobSort.dir==="desc"?" ▼":" ▲"):<span style={{color:"#ccc",fontSize:9}}> ↕</span>}
    </th>
  );

  const pill = (p) => (
    <span style={{display:"inline-block",fontSize:12,fontWeight:500,padding:"2px 8px",borderRadius:20,background:rBg(p),color:rFg(p)}}>
      {fmtP(p)}
    </span>
  );

  const barRow = (pct, col) => (
    <div style={{height:8,background:"#ECEEF1",borderRadius:4,overflow:"visible",position:"relative",margin:"4px 0"}}>
      <div style={{height:"100%",borderRadius:4,background:col,width:Math.min(pct*100,108).toFixed(1)+"%"}}/>
      <div style={{position:"absolute",top:-1,bottom:-1,width:1.5,background:"rgba(41,53,93,.25)",left:"91%"}}/>
    </div>
  );

  const coachesVisible = filterCoach ? [filterCoach]
    : filterCSM ? (()=>{ const i=lkHist(filterCSM); return i&&i.c?[i.c]:Object.keys(liveCoachTotals); })()
    : managerCoaches ? COACHES.filter(c=>managerCoaches.includes(c.e)).map(c=>c.e)
    : Object.keys(liveCoachTotals);

  // Shared churn data — used by Overview tile, Churn detail tab, and the full-list modal
  const churnCSMs = csms.filter(c=>c.mcc>0).sort((a,b)=>b.mcc-a.mcc);
  const allChurned = csms.reduce((s,c)=>s+(c.mcc||0),0);
  const allProducts = [...new Set(csms.flatMap(c=>(c.churned||[]).flatMap(a=>a.products||[])))];
  const allChurnedRows = churnCSMs.flatMap(c =>
    (c.churned||c.mch.map(n=>({name:n,products:[]}))).map(a=>({
      csm: dispName(c.n), coach: c.c.split(" ").slice(-1)[0],
      account: typeof a==="string"?a:a.name,
      products: typeof a==="string"?[]:(a.products||[]),
      eid: typeof a==="string"?"":a.eid||"",
    }))
  );
  const exportChurnCSV = () => {
    const header = ["CSM","Coach","Account","Enterprise ID","Products"];
    const rows = allChurnedRows.map(r=>[r.csm,r.coach,r.account,r.eid,r.products.join("; ")]);
    const csv = [header,...rows].map(r=>r.map(v=>'"'+String(v).replace(/"/g,'""')+'"').join(",")).join("\n");
    const a = document.createElement("a");
    a.href = "data:text/csv;charset=utf-8,"+encodeURIComponent(csvContent);
    a.download = "churned_accounts_"+new Date().toISOString().slice(0,10)+".csv";
    a.click();
  };

  // ── Q2 TRACKING — mirrors Q3 Tracking's tiles/table/expand design exactly,
  //    sourced from the Q2 Beginning/Ending Revenue book of business + change detail ──
  const renderQ2 = () => {
    const q2CSMs = csms; // already filtered by coach/manager/CSM via filtCSMs()

    // Classify each CSM's full account-level book using getDet().all (falls back to i/d if unavailable)
    const q2Data = q2CSMs.map(c => {
      const det = getDet(c.n) || {};
      const all = (det.all && det.all.length)
        ? det.all
        : [
            ...(det.i||[]).map(e=>({...e, status: e.b===0?"net_new":"increase"})),
            ...(det.d||[]).map(e=>({...e, status: e.m===0?"cancelled":"decrease"})),
          ];
      const netNewEntries   = all.filter(r => r.status === "net_new");
      const increaseEntries = all.filter(r => r.status === "increase");
      const cancelledEntries= all.filter(r => r.status === "cancelled");
      const decreaseEntries = all.filter(r => r.status === "decrease");
      const adjustmentEntries = all.filter(r => r.status === "adjustment");
      const netNewMrr    = netNewEntries.reduce((s,e)=>s+e.m, 0);
      const increaseMrr  = increaseEntries.reduce((s,e)=>s+e.n, 0);
      const cancelledMrr = cancelledEntries.reduce((s,e)=>s+e.b, 0);
      const decreaseMrr  = decreaseEntries.reduce((s,e)=>s+Math.abs(e.n), 0);
      const adjustmentMrr= adjustmentEntries.reduce((s,e)=>s+(e.adjAmount||0), 0);
      return {
        name: c.n,
        coach: c.c || "",
        boqAdjusted: c.boq,
        currentMrr:  c.lcm,
        netNewMrr, increaseMrr, cancelledMrr, decreaseMrr, adjustmentMrr,
        removedMrr: 0, // Q2 book of business has no separate "removed from report" tracking
        netNewCount: netNewEntries.length,
        cancelledCount: cancelledEntries.length,
        decreaseCount: decreaseEntries.length,
        adjustmentCount: adjustmentEntries.length,
        removedCount: 0,
        retPct: c.ret,
        // Full account/product-line book — includes unchanged accounts, not just changed ones
        acctRows: all.map(r => ({acct:r.a||"—",eid:r.e,boqMrr:r.b,curMrr:r.m,status:r.status,delta:r.n,adjAmount:r.adjAmount||0})),
      };
    });

    const totalBoqAdj    = q2Data.reduce((s,c)=>s+c.boqAdjusted, 0);
    const totalCurrent   = q2Data.reduce((s,c)=>s+c.currentMrr, 0);
    const totalNetNew    = q2Data.reduce((s,c)=>s+c.netNewMrr, 0);
    const totalIncrease  = q2Data.reduce((s,c)=>s+c.increaseMrr, 0);
    const totalCancelled = q2Data.reduce((s,c)=>s+c.cancelledMrr, 0);
    const totalDecrease  = q2Data.reduce((s,c)=>s+c.decreaseMrr, 0);
    const totalAdjustment= q2Data.reduce((s,c)=>s+c.adjustmentMrr, 0);
    const totalRemoved   = 0;
    const overallRet     = totalBoqAdj > 0 ? totalCurrent / totalBoqAdj : null;

    // Filter CSM table by active tile
    const csmsWithEvent = (type) => {
      if (type === "increase")   return new Set(q2Data.filter(c=>c.increaseMrr>0).map(c=>c.name));
      if (type === "cancelled")  return new Set(q2Data.filter(c=>c.cancelledMrr>0).map(c=>c.name));
      if (type === "decrease")   return new Set(q2Data.filter(c=>c.decreaseMrr>0).map(c=>c.name));
      if (type === "net_new")    return new Set(q2Data.filter(c=>c.netNewMrr>0).map(c=>c.name));
      if (type === "adjustment") return new Set(q2Data.filter(c=>c.adjustmentMrr>0).map(c=>c.name));
      if (type === "removed")    return new Set(); // never populated — Q2 model has no removed-account tracking
      return null;
    };
    const activeCsmSet = q2TileFilter ? csmsWithEvent(q2TileFilter) : null;
    const visibleCSMs  = activeCsmSet ? q2Data.filter(c => activeCsmSet.has(c.name)) : q2Data;

    const sortedCSMs = [...visibleCSMs].sort((a, b) => {
      const dir = q2Sort.dir === "asc" ? 1 : -1;
      const col = q2Sort.col;
      const va = a[col] ?? (col === "name" ? "" : 0);
      const vb = b[col] ?? (col === "name" ? "" : 0);
      if (col === "name") return dir * String(va).localeCompare(String(vb));
      return dir * ((Number(va)||0) - (Number(vb)||0));
    });

    const fmt$   = n => "$"+Number(n||0).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtPct = p => p!=null ? (p*100).toFixed(1)+"%" : "--";
    const retCol = p => p==null?"#808080":p>=0.9095?"#16a34a":p>=0.845?"#d97706":"#dc2626";

    const sortTh2 = (col, label, right) => {
      const active = q2Sort.col === col;
      return (
        <th key={col} onClick={()=>setQ2Sort(s=>({col, dir: s.col===col&&s.dir==="asc"?"desc":"asc"}))}
          style={{padding:"0 8px 8px 0",textAlign:right?"right":"left",fontSize:12,textTransform:"uppercase",
            color:active?"#29355D":"#808080",fontWeight:active?700:500,cursor:"pointer",
            borderBottom:"0.5px solid rgba(41,53,93,.08)",userSelect:"none",whiteSpace:"nowrap"}}>
          {label}{active?(q2Sort.dir==="asc"?" ↑":" ↓"):""}
        </th>
      );
    };

    const tileBtn2 = (label, value, sub, color, filterKey) => {
      const active = q2TileFilter === filterKey;
      return (
        <div key={filterKey} onClick={()=>{ setQ2TileFilter(active?null:filterKey); setQ2CSMFilter(null); }}
          style={{background:active?"#29355D":"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
            borderTop:"3px solid "+color,cursor:"pointer",transition:"all .15s",
            boxShadow:active?"0 2px 8px rgba(41,53,93,.15)":"none"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:active?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>{label}</div>
          <div style={{fontSize:22,fontWeight:600,color:active?"#fff":color,lineHeight:1,marginBottom:4}}>{value}</div>
          <div style={{fontSize:12,color:active?"rgba(255,255,255,.6)":"#808080"}}>{sub}</div>
        </div>
      );
    };

    const statusBadge2 = (s) => {
      const cfg = {
        increase: {bg:"#dcfce7",fg:"#166534",label:"Increase"},
        decrease: {bg:"#fef9c3",fg:"#854d0e",label:"Decrease"},
        net_new:  {bg:"#dcfce7",fg:"#166534",label:"Net New"},
        cancelled:{bg:"#fef9c3",fg:"#854d0e",label:"Cancelled"},
        removed:  {bg:"#fee2e2",fg:"#991b1b",label:"Removed"},
        unchanged:{bg:"#f3f4f6",fg:"#6b7280",label:"No Change"},
        adjustment:{bg:"#eff6ff",fg:"#1e40af",label:"Adjustment"},
      }[s]||{bg:"#f3f4f6",fg:"#374151",label:s};
      return <span style={{fontSize:12,fontWeight:500,padding:"1px 7px",borderRadius:20,background:cfg.bg,color:cfg.fg}}>{cfg.label}</span>;
    };

    const exportQ2CSV = () => {
      const rows = sortedCSMs.flatMap(c => c.acctRows
        .filter(r => !q2TileFilter || r.status === q2TileFilter)
        .map(r => ({ csm: c.name, coach: c.coach, ...r }))
      );
      if (!rows.length) return;
      const headers = ["CSM","Coach","Account","Enterprise ID","Event","BOQ MRR","Current MRR","Change","Adjustment Amount"];
      const csv = [headers.join(","), ...rows.map(r =>
        [r.csm,r.coach,r.acct,r.eid||"",r.status,r.boqMrr,r.curMrr,r.delta,r.status==="adjustment"?r.adjAmount:""]
        .map(v=>{ const s=String(v??"").replace(/"/g,'""'); return s.includes(",")||s.includes('"')?'"'+s+'"':s; })
        .join(",")
      )].join("\n");
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
      a.download = "Q2-"+(q2TileFilter||"all")+"-"+new Date().toISOString().slice(0,10)+".csv";
      a.click();
    };

    return (
      <div>
        {/* Preliminary data disclaimer */}
        <div style={{display:"flex",alignItems:"center",gap:8,background:"#FFF7ED",border:"0.5px solid rgba(217,119,6,.25)",
          borderRadius:8,padding:"9px 14px",marginBottom:14,fontSize:12,color:"#92400e"}}>
          <span style={{fontSize:14}}>⚠️</span>
          <span>
            <strong>Preliminary numbers.</strong> These figures include all submitted adjustments, which may not be fully approved yet.
            This view shows what results would look like if every submitted adjustment is accepted as-is — treat it as a working estimate, not final.
          </span>
        </div>

        {/* 7 tiles: Q2 Retention (reset), Beginning Book & Ending Book (info only), Increases/Decreases/Cancels/Adjustments (filters) */}
        {(()=>{
          const totalAcctsQ2 = sortedCSMs.reduce((s,c)=>s+c.acctRows.length,0);
          const avgAcctsQ2   = sortedCSMs.length>0 ? (totalAcctsQ2/sortedCSMs.length).toFixed(1) : "0";
          return (
        <div style={{display:"grid",gridTemplateColumns:"repeat(8,minmax(0,1fr))",gap:10,marginBottom:16}}>
          <div onClick={()=>{ setQ2TileFilter(null); setQ2CSMFilter(null); }}
            style={{background:!q2TileFilter?"#29355D":"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
              borderTop:"3px solid #29355D",cursor:"pointer",transition:"all .15s"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:!q2TileFilter?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>Q2 Retention</div>
            <div style={{fontSize:22,fontWeight:600,color:!q2TileFilter?"#fff":retCol(overallRet),lineHeight:1,marginBottom:4}}>{fmtPct(overallRet)}</div>
            <div style={{fontSize:12,color:!q2TileFilter?"rgba(255,255,255,.6)":"#808080"}}>goal 91%</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #5378FC"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Beginning Book</div>
            <div style={{fontSize:22,fontWeight:600,color:"#5378FC",lineHeight:1,marginBottom:4}}>{fmt$(totalBoqAdj)}</div>
            <div style={{fontSize:12,color:"#808080"}}>{q2Data.length} CSMs</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #29355D"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Ending Book</div>
            <div style={{fontSize:22,fontWeight:600,color:"#29355D",lineHeight:1,marginBottom:4}}>{fmt$(totalCurrent)}</div>
            <div style={{fontSize:12,color:"#808080"}}>current billing</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #6366f1"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Accounts Assigned</div>
            <div style={{fontSize:22,fontWeight:600,color:"#6366f1",lineHeight:1,marginBottom:4}}>{totalAcctsQ2}</div>
            <div style={{fontSize:12,color:"#808080"}}>{avgAcctsQ2} avg / CSM</div>
          </div>
          {tileBtn2("Increases",fmt$(totalIncrease),q2Data.reduce((s,c)=>s+c.acctRows.filter(r=>r.status==="increase").length,0)+" accounts","#16a34a","increase")}
          {tileBtn2("Decreases",fmt$(totalDecrease),q2Data.reduce((s,c)=>s+c.decreaseCount,0)+" accounts","#dc2626","decrease")}
          {tileBtn2("Cancels",fmt$(totalCancelled),q2Data.reduce((s,c)=>s+c.cancelledCount,0)+" accounts","#d97706","cancelled")}
          {tileBtn2("Adjustments",fmt$(totalAdjustment),q2Data.reduce((s,c)=>s+c.adjustmentCount,0)+" accounts","#1e40af","adjustment")}
        </div>
          );
        })()}

        {/* Sortable CSM table with inline expand */}
        <div style={{...S.card}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>
              {q2TileFilter ? sortedCSMs.length+" CSMs with "+q2TileFilter.replace(/_/g," ")+" — click name to expand" : "CSM Q2 Retention — click name to expand"}
            </div>
            <button onClick={exportQ2CSV}
              style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",
                background:"#fff",color:"#29355D",fontSize:13,fontWeight:500,cursor:"pointer"}}>
              ⬇ Export CSV
            </button>
          </div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              {sortTh2("name","CSM",false)}
              {sortTh2("boqAdjusted","BOQ (adj)",true)}
              {sortTh2("currentMrr","Current MRR",true)}
              {sortTh2("netNewMrr","Net New",true)}
              {sortTh2("removedMrr","Removed",true)}
              {sortTh2("cancelledMrr","Cancelled",true)}
              {sortTh2("increaseMrr","Increase",true)}
              {sortTh2("decreaseMrr","Decrease",true)}
              {sortTh2("adjustmentMrr","Adjustment",true)}
              <th key="retPct" onClick={()=>setQ2Sort(s=>({col:"retPct",dir:s.col==="retPct"&&s.dir==="asc"?"desc":"asc"}))} style={{padding:"0 8px 8px 24px",textAlign:"left",fontSize:12,textTransform:"uppercase",color:q2Sort.col==="retPct"?"#29355D":"#808080",fontWeight:q2Sort.col==="retPct"?700:500,cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.08)",userSelect:"none",whiteSpace:"nowrap"}}>{"Retention %"}{q2Sort.col==="retPct"?(q2Sort.dir==="asc"?" ↑":" ↓"):""}</th>
            </tr></thead>
            <tbody>
              {sortedCSMs.map(c => {
                const isOpen = q2CSMFilter === c.name;
                const acctRows = c.acctRows.filter(r => !q2TileFilter || r.status === q2TileFilter);
                return (
                  <React.Fragment key={c.name}>
                    <tr onClick={()=>setQ2CSMFilter(isOpen?null:c.name)}
                      style={{cursor:"pointer",background:isOpen?"rgba(41,53,93,.04)":"transparent"}}>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",fontWeight:500,color:"#29355D"}}>
                        <span style={{marginRight:6,fontSize:9,display:"inline-block",transition:"transform .15s",
                          transform:isOpen?"rotate(90deg)":"none",color:"#808080"}}>▶</span>
                        {dispName(c.name)}
                      </td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#808080"}}>{fmt$(c.boqAdjusted)}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>{fmt$(c.currentMrr)}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#16a34a"}}>{c.netNewMrr>0?"+"+fmt$(c.netNewMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#808080"}}>--</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.cancelledMrr>0?"#d97706":"#808080"}}>{c.cancelledMrr>0?"-"+fmt$(c.cancelledMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.increaseMrr>0?"#16a34a":"#808080"}}>{c.increaseMrr>0?"+"+fmt$(c.increaseMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.decreaseMrr>0?"#dc2626":"#808080"}}>{c.decreaseMrr>0?"-"+fmt$(c.decreaseMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.adjustmentMrr>0?"#1e40af":"#808080"}}>{c.adjustmentMrr>0?"+"+fmt$(c.adjustmentMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 24px",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)"}}>
                        <div style={{display:"flex",alignItems:"center",gap:8}}>
                          <div style={{width:80,height:5,background:"#ECEEF1",borderRadius:3,overflow:"hidden"}}>
                            <div style={{width:Math.min((c.retPct||0)*100,100).toFixed(1)+"%",height:"100%",background:retCol(c.retPct),borderRadius:3}}/>
                          </div>
                          <span style={{fontWeight:600,color:retCol(c.retPct)}}>{fmtPct(c.retPct)}</span>
                        </div>
                      </td>
                    </tr>
                    {isOpen && acctRows.length === 0 && (
                      <tr><td colSpan={10} style={{padding:"8px 0 8px 24px",borderBottom:"0.5px solid rgba(41,53,93,.08)",
                        color:"#808080",fontSize:13,fontStyle:"italic"}}>
                        No {q2TileFilter?q2TileFilter.replace(/_/g," "):"tracked changes"} for {dispName(c.name)} this quarter
                      </td></tr>
                    )}
                    {isOpen && acctRows.length > 0 && (() => {
                      // Derive sortable values per row and apply current sort
                      const rowsWithVals = acctRows.map(r => ({
                        ...r,
                        netNewVal:   r.status==="net_new"   ? r.curMrr : 0,
                        cancelledVal:r.status==="cancelled" ? r.boqMrr : 0,
                        increaseVal: r.status==="increase"  ? r.delta  : 0,
                        decreaseVal: r.status==="decrease"  ? Math.abs(r.delta) : 0,
                        adjVal:      r.status==="adjustment"? r.adjAmount : 0,
                      }));
                      const sortedAcctRows = [...rowsWithVals].sort((a,b) => {
                        const dir = q2AcctSort.dir==="asc" ? 1 : -1;
                        const col = q2AcctSort.col;
                        if (col==="acct") return dir*a.acct.localeCompare(b.acct);
                        const va = col==="boqMrr"?a.boqMrr:col==="curMrr"?a.curMrr:col==="netNewVal"?a.netNewVal:col==="cancelledVal"?a.cancelledVal:col==="increaseVal"?a.increaseVal:col==="decreaseVal"?a.decreaseVal:col==="adjVal"?a.adjVal:0;
                        const vb = col==="boqMrr"?b.boqMrr:col==="curMrr"?b.curMrr:col==="netNewVal"?b.netNewVal:col==="cancelledVal"?b.cancelledVal:col==="increaseVal"?b.increaseVal:col==="decreaseVal"?b.decreaseVal:col==="adjVal"?b.adjVal:0;
                        return dir*(va-vb);
                      });
                      const aTh = (col,label,right=true) => {
                        const active = q2AcctSort.col===col;
                        return (
                          <th key={col} onClick={()=>setQ2AcctSort(s=>({col,dir:s.col===col&&s.dir==="asc"?"desc":"asc"}))}
                            style={{padding:"4px 8px 4px 0",textAlign:right?"right":"left",fontSize:12,
                              textTransform:"uppercase",color:active?"#29355D":"#808080",fontWeight:active?700:500,
                              cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"}}>
                            {label}{active?(q2AcctSort.dir==="asc"?" ↑":" ↓"):""}
                          </th>
                        );
                      };
                      return (
                      <tr>
                        <td colSpan={10} style={{padding:"0 0 12px 24px",borderBottom:"0.5px solid rgba(41,53,93,.08)",background:"rgba(41,53,93,.02)"}}>
                          <div style={{fontSize:12,color:"#808080",padding:"6px 0 4px",fontStyle:"italic"}}>
                            {sortedAcctRows.length} accounts{q2TileFilter?" · filtered: "+q2TileFilter.replace(/_/g," "):""}
                          </div>
                          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13,tableLayout:"fixed"}}>
                            <colgroup>
                              <col style={{width:"28%"}}/><col style={{width:"8%"}}/><col style={{width:"8%"}}/>
                              <col style={{width:"7%"}}/><col style={{width:"7%"}}/><col style={{width:"7%"}}/>
                              <col style={{width:"7%"}}/><col style={{width:"7%"}}/><col style={{width:"9%"}}/><col style={{width:"10%"}}/>
                            </colgroup>
                            <thead><tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                              {aTh("acct","Account",false)}
                              {aTh("boqMrr","BOQ MRR")}
                              {aTh("curMrr","Current MRR")}
                              {aTh("netNewVal","Net New")}
                              <th style={{padding:"4px 8px 4px 0",textAlign:"right",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,whiteSpace:"nowrap"}}>Removed</th>
                              {aTh("cancelledVal","Cancelled")}
                              {aTh("increaseVal","Increase")}
                              {aTh("decreaseVal","Decrease")}
                              {aTh("adjVal","Adjustment")}
                              <th style={{padding:"4px 0 4px 24px",textAlign:"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>Status</th>
                            </tr></thead>
                            <tbody>
                              {sortedAcctRows.map((r,i)=>{
                                const isIncrease = r.status==="increase";
                                const isDecrease = r.status==="decrease";
                                const isNetNew   = r.status==="net_new";
                                const isCancelled= r.status==="cancelled";
                                const isAdj      = r.status==="adjustment";
                                return (
                                  <tr key={i} style={{borderTop:"0.5px solid rgba(41,53,93,.05)"}}>
                                    <td style={{padding:"5px 8px 5px 0",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{r.acct}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#808080"}}>{r.boqMrr>0?fmt$(r.boqMrr):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right"}}>{r.curMrr>0?fmt$(r.curMrr):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#16a34a"}}>{isNetNew?"+"+fmt$(r.curMrr):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#808080"}}>--</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#d97706"}}>{isCancelled?"-"+fmt$(r.boqMrr):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#16a34a"}}>{isIncrease?"+"+fmt$(r.delta):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#dc2626"}}>{isDecrease?"-"+fmt$(Math.abs(r.delta)):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#1e40af"}}>{isAdj?"+"+fmt$(r.adjAmount):"--"}</td>
                                    <td style={{padding:"5px 0 5px 24px"}}>{statusBadge2(r.status)}</td>
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </td>
                      </tr>
                      );
                    })()}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  // ── Q2 DOMO BOB — finalized single-sheet version (BOQ + End of Quarter already joined) ──
  const renderQ2DomoBoB = () => {
    const pf = v => { const x = parseFloat(String(v||"0").replace(/[$,]/g,"")); return isNaN(x)?0:x; };
    const getCol = (row, ...names) => {
      for (const n of names) {
        const k = Object.keys(row).find(k => k.toLowerCase().replace(/[^a-z]/g,"") === n.toLowerCase().replace(/[^a-z]/g,""));
        if (k && row[k] !== undefined && row[k] !== "") return row[k];
      }
      return "";
    };
    const lfSwap = raw => {
      const s = String(raw||"").trim();
      if (!s) return "";
      if (s.includes(",")) {
        const [last, first] = s.split(",", 2);
        return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
      }
      return s;
    };

    if (q2DomoBoq.length === 0) return (
      <div style={{...S.card,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>📊</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Q2 Domo BoB — waiting on data</div>
        <div style={{fontSize:12}}>Paste the finalized Q2 account-level export into the connected Google Sheet tab to populate this view.</div>
      </div>
    );

    // ── Parse: one row per account already has BOQ + End of Quarter directly ──
    const allRows = [];
    q2DomoBoq.forEach(r => {
      const csmRaw = String(getCol(r,"CSM Name")||"").trim();
      if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw)) return;
      const acct = String(getCol(r,"Account Name")||"").trim();
      const eidRaw = String(getCol(r,"Enterprise ID","Enterprise Id")||"").trim();
      const isAdjustment = /adjustment/i.test(acct) || /no\s*eid/i.test(eidRaw);
      const eid = isAdjustment ? "" : eidRaw.toUpperCase();
      const boq = pf(getCol(r,"Beginning of Quarter"));
      const cur = pf(getCol(r,"End of Quarter"));
      const csmName = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      const delta = cur - boq;
      const ret = boq > 0 ? cur/boq : null;

      let status;
      if (isAdjustment) status = "adjustment";
      else if (boq === 0 && cur > 0) status = "net_new";
      else if (boq > 0 && cur === 0) status = "cancelled";
      else if (Math.abs(delta) < 0.5) status = "unchanged";
      else if (delta > 0) status = "increase";
      else status = "decrease";

      allRows.push({eid, csm:csmName, acct, boq, cur, delta, ret, status, adjAmount: isAdjustment ? Math.abs(cur) : 0});
    });

    // ── Scope by coach/manager/CSM filters from the top of the page ──────────
    const scopedRows = allRows.filter(r => {
      const i = lkHist(norm(r.csm)) || lkHist(r.csm);
      if (managerCoaches && !(i && managerCoaches.includes(i.c))) return false;
      if (filterCoach && (i && i.c) !== filterCoach) return false;
      if (filterCSM && norm(r.csm) !== filterCSM && r.csm !== filterCSM) return false;
      return true;
    });

    // ── Group by CSM ───────────────────────────────────────────────────────────
    const csmGroups = {};
    scopedRows.forEach(r => {
      const key = r.csm || "(unknown)";
      if (!csmGroups[key]) csmGroups[key] = {
        name:key, boq:0, cur:0,
        increaseMrr:0, decreaseMrr:0, cancelledMrr:0, adjustmentMrr:0,
        increaseCount:0, decreaseCount:0, cancelledCount:0, adjustmentCount:0,
        rows:[],
      };
      const g = csmGroups[key];
      g.boq += r.boq;
      if (r.status !== "adjustment") g.cur += r.cur; // adjustment cur added separately via adjAmount
      g.rows.push(r);
      if (r.status==="increase")   { g.increaseMrr  += r.delta;           g.increaseCount++;   }
      if (r.status==="decrease")   { g.decreaseMrr  += Math.abs(r.delta); g.decreaseCount++;   }
      if (r.status==="cancelled")  { g.cancelledMrr += r.boq;             g.cancelledCount++;  }
      if (r.status==="adjustment") { g.adjustmentMrr+= r.adjAmount;       g.adjustmentCount++; g.cur += r.adjAmount; }
    });
    const q2dData = Object.values(csmGroups).map(g => ({...g, delta:g.cur-g.boq, retPct: g.boq>0 ? g.cur/g.boq : null}));

    const totalBoq        = q2dData.reduce((s,c)=>s+c.boq, 0);
    const totalCur        = q2dData.reduce((s,c)=>s+c.cur, 0);
    const totalIncrease   = q2dData.reduce((s,c)=>s+c.increaseMrr, 0);
    const totalDecrease   = q2dData.reduce((s,c)=>s+c.decreaseMrr, 0);
    const totalCancelled  = q2dData.reduce((s,c)=>s+c.cancelledMrr, 0);
    const totalAdjustment = q2dData.reduce((s,c)=>s+c.adjustmentMrr, 0);
    const overallRet       = totalBoq > 0 ? totalCur/totalBoq : null;

    // ── Filter CSM table by active tile ───────────────────────────────────────
    const csmsWithEvent = (type) => {
      if (type === "increase")   return new Set(q2dData.filter(c=>c.increaseMrr>0).map(c=>c.name));
      if (type === "decrease")   return new Set(q2dData.filter(c=>c.decreaseMrr>0).map(c=>c.name));
      if (type === "cancelled")  return new Set(q2dData.filter(c=>c.cancelledMrr>0).map(c=>c.name));
      if (type === "adjustment") return new Set(q2dData.filter(c=>c.adjustmentMrr>0).map(c=>c.name));
      return null;
    };
    const activeCsmSet = q2dTileFilter ? csmsWithEvent(q2dTileFilter) : null;
    const visibleCSMs  = activeCsmSet ? q2dData.filter(c => activeCsmSet.has(c.name)) : q2dData;

    const sortedCSMs = [...visibleCSMs].sort((a, b) => {
      const dir = q2dSort.dir === "asc" ? 1 : -1;
      const col = q2dSort.col;
      const va = a[col] ?? (col === "name" ? "" : 0);
      const vb = b[col] ?? (col === "name" ? "" : 0);
      if (col === "name") return dir * String(va).localeCompare(String(vb));
      return dir * ((Number(va)||0) - (Number(vb)||0));
    });

    const fmt$   = n => "$"+Number(n||0).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtPct = p => p!=null ? (p*100).toFixed(1)+"%" : "--";
    const retCol = p => p==null?"#808080":p>=0.9095?"#16a34a":p>=0.845?"#d97706":"#dc2626";

    const sortTh = (col, label, right) => {
      const active = q2dSort.col === col;
      return (
        <th key={col} onClick={()=>setQ2dSort(s=>({col, dir: s.col===col&&s.dir==="asc"?"desc":"asc"}))}
          style={{padding:"0 8px 8px 0",textAlign:right?"right":"left",fontSize:12,textTransform:"uppercase",
            color:active?"#29355D":"#808080",fontWeight:active?700:500,cursor:"pointer",
            borderBottom:"0.5px solid rgba(41,53,93,.08)",userSelect:"none",whiteSpace:"nowrap"}}>
          {label}{active?(q2dSort.dir==="asc"?" ↑":" ↓"):""}
        </th>
      );
    };

    const tileBtn = (label, value, sub, color, filterKey) => {
      const active = q2dTileFilter === filterKey;
      return (
        <div key={filterKey} onClick={()=>{ setQ2dTileFilter(active?null:filterKey); setQ2dCSMFilter(null); }}
          style={{background:active?"#29355D":"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
            borderTop:"3px solid "+color,cursor:"pointer",transition:"all .15s",
            boxShadow:active?"0 2px 8px rgba(41,53,93,.15)":"none"}}>
          <div style={{fontSize:12,textTransform:"uppercase",color:active?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>{label}</div>
          <div style={{fontSize:22,fontWeight:600,color:active?"#fff":color,lineHeight:1,marginBottom:4}}>{value}</div>
          <div style={{fontSize:12,color:active?"rgba(255,255,255,.6)":"#808080"}}>{sub}</div>
        </div>
      );
    };

    const exportQ2dCSV = () => {
      const rows = sortedCSMs.flatMap(c => c.rows
        .filter(r => !q2dTileFilter || r.status === q2dTileFilter)
        .map(r => ({ csm: c.name, ...r }))
      );
      if (!rows.length) return;
      const headers = ["CSM","Account","Enterprise ID","BOQ","Current","Change","Retention %","Status","Adjustment Amount"];
      const csv = [headers.join(","), ...rows.map(r =>
        [dispName(r.csm),r.acct,r.eid,r.boq,r.cur,r.delta,r.ret!=null?(r.ret*100).toFixed(1):"",r.status,r.status==="adjustment"?r.adjAmount:""]
        .map(v=>{ const s=String(v??"").replace(/"/g,'""'); return s.includes(",")||s.includes('"')?'"'+s+'"':s; })
        .join(",")
      )].join("\n");
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
      a.download = "Q2-Domo-BoB-"+(q2dTileFilter||"all")+"-"+new Date().toISOString().slice(0,10)+".csv";
      a.click();
    };

    return (
      <div>
        {/* 7 tiles: Retention (reset), Beginning/Current Book (info), Increases/Decreases/Cancelled/Adjustments (filters) */}
        {(()=>{
          const totalAcctsQ2d = sortedCSMs.reduce((s,c)=>s+c.rows.length,0);
          const avgAcctsQ2d   = sortedCSMs.length>0 ? (totalAcctsQ2d/sortedCSMs.length).toFixed(1) : "0";
          return (
        <div style={{display:"grid",gridTemplateColumns:"repeat(8,minmax(0,1fr))",gap:10,marginBottom:16}}>
          <div onClick={()=>{ setQ2dTileFilter(null); setQ2dCSMFilter(null); }}
            style={{background:!q2dTileFilter?"#29355D":"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
              borderTop:"3px solid #29355D",cursor:"pointer",transition:"all .15s"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:!q2dTileFilter?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>Q2 Retention</div>
            <div style={{fontSize:22,fontWeight:600,color:!q2dTileFilter?"#fff":retCol(overallRet),lineHeight:1,marginBottom:4}}>{fmtPct(overallRet)}</div>
            <div style={{fontSize:12,color:!q2dTileFilter?"rgba(255,255,255,.6)":"#808080"}}>goal 91%</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #5378FC"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Beginning Book</div>
            <div style={{fontSize:22,fontWeight:600,color:"#5378FC",lineHeight:1,marginBottom:4}}>{fmt$(totalBoq)}</div>
            <div style={{fontSize:12,color:"#808080"}}>{q2dData.length} CSMs</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #29355D"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Current MRR</div>
            <div style={{fontSize:22,fontWeight:600,color:"#29355D",lineHeight:1,marginBottom:4}}>{fmt$(totalCur)}</div>
            <div style={{fontSize:12,color:"#808080"}}>end of quarter</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #6366f1"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Accounts Assigned</div>
            <div style={{fontSize:22,fontWeight:600,color:"#6366f1",lineHeight:1,marginBottom:4}}>{totalAcctsQ2d}</div>
            <div style={{fontSize:12,color:"#808080"}}>{avgAcctsQ2d} avg / CSM</div>
          </div>
          {tileBtn("Increases",fmt$(totalIncrease),q2dData.reduce((s,c)=>s+c.increaseCount,0)+" accounts","#16a34a","increase")}
          {tileBtn("Decreases",fmt$(totalDecrease),q2dData.reduce((s,c)=>s+c.decreaseCount,0)+" accounts","#dc2626","decrease")}
          {tileBtn("Cancelled",fmt$(totalCancelled),q2dData.reduce((s,c)=>s+c.cancelledCount,0)+" accounts","#d97706","cancelled")}
          {tileBtn("Adjustments",fmt$(totalAdjustment),q2dData.reduce((s,c)=>s+c.adjustmentCount,0)+" accounts","#1e40af","adjustment")}
        </div>
          );
        })()}

        {/* Sortable CSM table with inline expand */}
        <div style={{...S.card}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500}}>
              {q2dTileFilter ? sortedCSMs.length+" CSMs with "+q2dTileFilter.replace(/_/g," ")+" — click name to expand" : "CSM Retention — click name to expand"}
            </div>
            <button onClick={exportQ2dCSV}
              style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",
                background:"#fff",color:"#29355D",fontSize:13,fontWeight:500,cursor:"pointer"}}>
              ⬇ Export CSV
            </button>
          </div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              {sortTh("name","CSM",false)}
              {sortTh("boq","BOQ",true)}
              {sortTh("cur","Current MRR",true)}
              {sortTh("increaseMrr","Increase",true)}
              {sortTh("decreaseMrr","Decrease",true)}
              {sortTh("cancelledMrr","Cancelled",true)}
              {sortTh("adjustmentMrr","Adjustment",true)}
              <th onClick={()=>setQ2dSort(s=>({col:"retPct",dir:s.col==="retPct"&&s.dir==="asc"?"desc":"asc"}))}
                style={{padding:"0 8px 8px 24px",textAlign:"left",fontSize:12,textTransform:"uppercase",
                  color:q2dSort.col==="retPct"?"#29355D":"#808080",fontWeight:q2dSort.col==="retPct"?700:500,
                  cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"}}>
                Retention %{q2dSort.col==="retPct"?(q2dSort.dir==="asc"?" ↑":" ↓"):""}
              </th>
            </tr></thead>
            <tbody>
              {sortedCSMs.map(c => {
                const isOpen = q2dCSMFilter === c.name;
                const acctRows = c.rows.filter(r => !q2dTileFilter || r.status === q2dTileFilter);
                return (
                  <React.Fragment key={c.name}>
                    <tr onClick={()=>setQ2dCSMFilter(isOpen?null:c.name)}
                      style={{cursor:"pointer",background:isOpen?"rgba(41,53,93,.04)":"transparent"}}>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",fontWeight:500,color:"#29355D"}}>
                        <span style={{marginRight:6,fontSize:9,display:"inline-block",transition:"transform .15s",
                          transform:isOpen?"rotate(90deg)":"none",color:"#808080"}}>▶</span>
                        {dispName(c.name)}
                      </td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:"#808080"}}>{fmt$(c.boq)}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right"}}>{fmt$(c.cur)}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.increaseMrr>0?"#16a34a":"#808080"}}>{c.increaseMrr>0?"+"+fmt$(c.increaseMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.decreaseMrr>0?"#dc2626":"#808080"}}>{c.decreaseMrr>0?"-"+fmt$(c.decreaseMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.cancelledMrr>0?"#d97706":"#808080"}}>{c.cancelledMrr>0?"-"+fmt$(c.cancelledMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 0",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:c.adjustmentMrr>0?"#1e40af":"#808080"}}>{c.adjustmentMrr>0?"+"+fmt$(c.adjustmentMrr):"--"}</td>
                      <td style={{padding:"8px 8px 8px 24px",borderBottom:isOpen?"none":"0.5px solid rgba(41,53,93,.05)"}}>
                        <div style={{display:"flex",alignItems:"center",gap:8}}>
                          <div style={{width:80,height:5,background:"#ECEEF1",borderRadius:3,overflow:"hidden"}}>
                            <div style={{width:Math.min((c.retPct||0)*100,100).toFixed(1)+"%",height:"100%",background:retCol(c.retPct),borderRadius:3}}/>
                          </div>
                          <span style={{fontWeight:600,color:retCol(c.retPct)}}>{fmtPct(c.retPct)}</span>
                        </div>
                      </td>
                    </tr>
                    {isOpen && acctRows.length === 0 && (
                      <tr><td colSpan={8} style={{padding:"8px 0 8px 24px",borderBottom:"0.5px solid rgba(41,53,93,.08)",
                        color:"#808080",fontSize:13,fontStyle:"italic"}}>
                        No {q2dTileFilter?q2dTileFilter.replace(/_/g," "):"tracked"} accounts for {dispName(c.name)}
                      </td></tr>
                    )}
                    {isOpen && acctRows.length > 0 && (() => {
                      const sortedAcctRows = [...acctRows].sort((a,b) => {
                        const dir = q2dAcctSort.dir==="asc"?1:-1;
                        const col = q2dAcctSort.col;
                        const val = (r) => {
                          if (col==="acct") return r.acct;
                          if (col==="boq") return r.boq;
                          if (col==="cur") return r.cur;
                          if (col==="ret") return r.ret??-1;
                          if (col==="increase")  return r.status==="increase"  ? r.delta : 0;
                          if (col==="decrease")  return r.status==="decrease"  ? Math.abs(r.delta) : 0;
                          if (col==="cancelled") return r.status==="cancelled" ? r.boq : 0;
                          if (col==="adjustment")return r.status==="adjustment"? r.adjAmount : 0;
                          return 0;
                        };
                        if (col==="acct") return dir*a.acct.localeCompare(b.acct);
                        return dir*(val(a)-val(b));
                      });
                      const aTh = (col,label,right=true) => {
                        const active = q2dAcctSort.col===col;
                        return (
                          <th key={col} onClick={()=>setQ2dAcctSort(s=>({col,dir:s.col===col&&s.dir==="asc"?"desc":"asc"}))}
                            style={{padding:"4px 8px 4px 0",textAlign:right?"right":"left",fontSize:12,
                              textTransform:"uppercase",color:active?"#29355D":"#808080",fontWeight:active?700:500,
                              cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"}}>
                            {label}{active?(q2dAcctSort.dir==="asc"?" ↑":" ↓"):""}
                          </th>
                        );
                      };
                      return (
                        <tr>
                          <td colSpan={8} style={{padding:"0 0 12px 24px",borderBottom:"0.5px solid rgba(41,53,93,.08)",background:"rgba(41,53,93,.02)"}}>
                            <div style={{fontSize:12,color:"#808080",padding:"6px 0 4px",fontStyle:"italic"}}>
                              {sortedAcctRows.length} accounts{q2dTileFilter?" · filtered: "+q2dTileFilter.replace(/_/g," "):""}
                            </div>
                            <table style={{width:"100%",borderCollapse:"collapse",fontSize:13,tableLayout:"fixed"}}>
                              <colgroup>
                                <col style={{width:"24%"}}/><col style={{width:"11%"}}/><col style={{width:"9%"}}/>
                                <col style={{width:"9%"}}/><col style={{width:"8%"}}/><col style={{width:"8%"}}/>
                                <col style={{width:"9%"}}/><col style={{width:"8%"}}/><col style={{width:"14%"}}/>
                              </colgroup>
                              <thead><tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                                {aTh("acct","Account",false)}
                                <th style={{padding:"4px 8px 4px 0",textAlign:"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>EID</th>
                                {aTh("boq","BOQ")}
                                {aTh("cur","Current")}
                                {aTh("increase","Increase")}
                                {aTh("decrease","Decrease")}
                                {aTh("cancelled","Cancelled")}
                                {aTh("adjustment","Adjustment")}
                                {aTh("ret","Retention %")}
                              </tr></thead>
                              <tbody>
                                {sortedAcctRows.map((r,i)=>{
                                  const isIncrease = r.status==="increase";
                                  const isDecrease = r.status==="decrease";
                                  const isCancelled= r.status==="cancelled";
                                  const isAdj      = r.status==="adjustment";
                                  return (
                                  <tr key={i} style={{borderTop:"0.5px solid rgba(41,53,93,.05)"}}>
                                    <td style={{padding:"5px 8px 5px 0",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{r.acct}</td>
                                    <td style={{padding:"5px 8px 5px 0",fontFamily:"monospace",fontSize:12,color:"#808080"}}>{r.eid||"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:"#808080"}}>{r.boq>0?fmt$(r.boq):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right"}}>{r.cur>0?fmt$(r.cur):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:isIncrease?"#16a34a":"#808080"}}>{isIncrease?"+"+fmt$(r.delta):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:isDecrease?"#dc2626":"#808080"}}>{isDecrease?"-"+fmt$(Math.abs(r.delta)):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:isCancelled?"#d97706":"#808080"}}>{isCancelled?"-"+fmt$(r.boq):"--"}</td>
                                    <td style={{padding:"5px 8px 5px 0",textAlign:"right",color:isAdj?"#1e40af":"#808080"}}>{isAdj?"+"+fmt$(r.adjAmount):"--"}</td>
                                    <td style={{padding:"5px 0 5px 24px",fontWeight:600,color:retCol(r.ret)}}>{fmtPct(r.ret)}</td>
                                  </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </td>
                        </tr>
                      );
                    })()}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  };


  const renderSFPreview = () => {
    // ── Q3 SF-based BoB — live once sfBobRows is populated, otherwise falls
    // back to the static pre-build snapshot from q3_BoB_8-25.xlsx. Source
    // methodology mirrors that workbook's "SF retention detail" / "BoB
    // Retention" / "CSM Retention" tabs: compare Q3 BoQ (per-L2-line,
    // beginning-of-quarter) against a fresh Salesforce Current SaaS Revenue
    // pull. Per that workbook's own rule: an account with no BOQ record
    // ("Added") counts its current value as its own BOQ — 100% retained by
    // definition — rather than showing as infinite/undefined growth.
    //
    // WORTH KNOWING: in the original static snapshot, 3,680 of 7,783 accounts
    // (47%) were classified "Added" — i.e. no matching BOQ record was found.
    // That's a very large share to be "new logos" in one quarter; the likely
    // explanation is that the Salesforce-sourced pull is more complete than
    // whatever process built the prior baseline, not that half the book is
    // genuinely brand new. Worth periodically re-checking this % once live.
    //
    // CAUTION: Current SaaS Revenue values are in LOCAL CURRENCY (USD/AUD/NZD)
    // and are NOT FX-converted (several CSMs — Dave Crisler, Sylvia Appla,
    // Warda Gul, Matt Daly, Tracy-Ann Gaudencio — have AU/NZ books). Any $
    // total spanning those CSMs blends currencies as if equivalent. This is a
    // limitation of the source data, not something introduced here.
    if (!sfBobRows || sfBobRows.length === 0) return (
      <div style={{...S.card,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>📊</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Q3 BoB — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the Q3 BoQ and Current SaaS Revenue sheets are populated and published to populate this view.</div>
      </div>
    );
    const dataSource = sfBobRows;
    const fmt$   = n => n==null?"--":"$"+Math.abs(n).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtPct = p => p==null?"--":(p*100).toFixed(1)+"%";
    const fmtNet = n => n==null?"--":(n>=0?"+":"")+fmt$(n);
    const retCol = r => r==null?"#808080":r>=0.91?"#16a34a":r>=0.85?"#d97706":"#dc2626";

    const lfSwap = raw => {
      const s = String(raw||"").trim();
      if (!s) return "";
      if (s.includes(",")) {
        const [last, first] = s.split(",", 2);
        return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
      }
      return s;
    };

    const allRows = dataSource.map(([csmRaw, eid, acct, boq, cur, status]) => {
      const csm = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      const delta = cur - boq;
      const ret = boq > 0 ? cur/boq : (status==="Added" ? 1 : null);
      return {eid, csm, acct, boq, cur, delta, ret, status};
    });

    // ── Scope by coach/manager/CSM filters — identical pattern to Q3 Domo BoB ──
    const scopedRows = allRows.filter(r => {
      const i = lkHist(norm(r.csm)) || lkHist(r.csm);
      if (managerCoaches && !(i && managerCoaches.includes(i.c))) return false;
      if (filterCoach && (i && i.c) !== filterCoach) return false;
      if (filterCSM && norm(r.csm) !== filterCSM && r.csm !== filterCSM) return false;
      return true;
    });

    // ── Unmatched-coach diagnostic, same pattern used elsewhere this session ──
    const sfCsmNamesResolved = new Set(allRows.map(r=>norm(r.csm)).filter(Boolean));
    const missingFromSF = filterCoach ? Object.keys(ROSTER)
      .filter(key => ROSTER[key].c === filterCoach)
      .map(key => norm(key))
      .filter(name => !sfCsmNamesResolved.has(name))
      : [];

    // ── Group by CSM ─────────────────────────────────────────────────────────
    const csmGroups = {};
    scopedRows.forEach(r => {
      const key = r.csm || "(unknown)";
      if (!csmGroups[key]) csmGroups[key] = {
        name:key, boq:0, cur:0,
        increaseMrr:0, decreaseMrr:0, cancelledMrr:0, addedMrr:0,
        increaseCount:0, decreaseCount:0, cancelledCount:0, addedCount:0,
        rows:[],
      };
      const g = csmGroups[key];
      g.boq += r.boq; g.cur += r.cur; g.rows.push(r);
      if (r.status==="Increase") { g.increaseMrr  += r.delta;          g.increaseCount++;  }
      if (r.status==="Decrease") { g.decreaseMrr  += Math.abs(r.delta); g.decreaseCount++;  }
      if (r.status==="Lost")     { g.cancelledMrr += r.boq;             g.cancelledCount++; }
      if (r.status==="Added")    { g.addedMrr     += r.cur;             g.addedCount++;     }
    });
    const sfData = Object.values(csmGroups).map(g => {
      const cov = acctCoverageByCsm[norm(g.name)] || acctCoverageByCsm[g.name] || {cadenceAccts:0, onboardingAccts:0, activeAccts:0, reactiveAccts:0};
      return {...g, delta:g.cur-g.boq, retPct: g.boq>0 ? g.cur/g.boq : null, acctsAssigned: g.rows.length, cadenceAccts: cov.cadenceAccts, onboardingAccts: cov.onboardingAccts, activeAccts: cov.activeAccts, reactiveAccts: cov.reactiveAccts};
    });

    const totalBoq       = sfData.reduce((s,c)=>s+c.boq, 0);
    const totalCur        = sfData.reduce((s,c)=>s+c.cur, 0);
    const totalIncrease  = sfData.reduce((s,c)=>s+c.increaseMrr, 0);
    const totalDecrease  = sfData.reduce((s,c)=>s+c.decreaseMrr, 0);
    const totalCancelled = sfData.reduce((s,c)=>s+c.cancelledMrr, 0);
    const totalAdded     = sfData.reduce((s,c)=>s+c.addedMrr, 0);
    const overallRet     = totalBoq > 0 ? totalCur/totalBoq : null;
    const totalCadenceAccts    = sfData.reduce((s,c)=>s+c.cadenceAccts, 0);
    const totalOnboardingAccts = sfData.reduce((s,c)=>s+c.onboardingAccts, 0);
    const totalActiveAccts     = sfData.reduce((s,c)=>s+c.activeAccts, 0);
    const totalReactiveAccts   = sfData.reduce((s,c)=>s+c.reactiveAccts, 0);

    const csmsWithEvent = type => {
      if (type==="increase")  return new Set(sfData.filter(c=>c.increaseMrr>0).map(c=>c.name));
      if (type==="decrease")  return new Set(sfData.filter(c=>c.decreaseMrr>0).map(c=>c.name));
      if (type==="cancelled") return new Set(sfData.filter(c=>c.cancelledMrr>0).map(c=>c.name));
      if (type==="added")     return new Set(sfData.filter(c=>c.addedMrr>0).map(c=>c.name));
      return null;
    };
    const activeCsmSet = sfTileFilter ? csmsWithEvent(sfTileFilter) : null;
    const visibleCSMs  = activeCsmSet ? sfData.filter(c=>activeCsmSet.has(c.name)) : sfData;

    const sortedCSMs = [...visibleCSMs].sort((a,b) => {
      const av = a[sfSort.col]??-999, bv = b[sfSort.col]??-999;
      const cmp = typeof av==="string" || typeof bv==="string"
        ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase())
        : av-bv;
      return sfSort.dir==="asc" ? cmp : -cmp;
    });

    const thSort = (col, label, align="right") => (
      <th onClick={()=>setSfSort(s=>({col, dir:s.col===col?(s.dir==="asc"?"desc":"asc"):"asc"}))}
        style={{padding:"8px 10px",textAlign:align,fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
        {label} {sfSort.col===col?(sfSort.dir==="asc"?"↑":"↓"):""}
      </th>
    );

    const tileBtn = (label, val, sub, col, key) => (
      <div onClick={()=>setSfTileFilter(f=>f===key?null:key)}
        style={{background:sfTileFilter===key?col:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
          borderTop:"3px solid "+col,cursor:"pointer",transition:"all .15s"}}>
        <div style={{fontSize:12,textTransform:"uppercase",color:sfTileFilter===key?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>{label}</div>
        <div style={{fontSize:22,fontWeight:600,color:sfTileFilter===key?"#fff":col,lineHeight:1,marginBottom:4}}>{val}</div>
        <div style={{fontSize:12,color:sfTileFilter===key?"rgba(255,255,255,.6)":"#808080"}}>{sub}</div>
      </div>
    );

    const totalAcctsSF = sortedCSMs.reduce((s,c)=>s+(c.rows||[]).length, 0);
    const avgAcctsSF   = sortedCSMs.length>0 ? (totalAcctsSF/sortedCSMs.length).toFixed(1) : "0";

    return (
      <div>
        <div style={{background:"rgba(22,163,74,.08)",border:"0.5px solid rgba(22,163,74,.35)",borderRadius:8,padding:"12px 16px",marginBottom:14,fontSize:12,color:"#29355D"}}>
          ✅ Live — refreshes automatically from the Q3 BoQ + Current SaaS Revenue sheets. {totalAcctsSF>0 && <>{sfData.reduce((s,c)=>s+c.addedCount,0)} of {totalAcctsSF} accounts ({totalAcctsSF>0?Math.round(sfData.reduce((s,c)=>s+c.addedCount,0)/totalAcctsSF*100):0}%) are classified "Added" (no matching BOQ record found) and count as 100% retained by this methodology's own rule — worth periodically confirming that's not just the baseline being incomplete. Also note: Current SaaS Revenue values are in local currency (USD/AUD/NZD), not FX-converted.</>}
        </div>
        {missingFromSF.length>0 && (
          <div style={{background:"rgba(217,119,6,.08)",border:"0.5px solid rgba(217,119,6,.3)",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:12,color:"#92400e"}}>
            ⚠ {missingFromSF.length} team member{missingFromSF.length===1?"":"s"} {missingFromSF.length===1?"has":"have"} no rows in this SF BoB pull: <b>{missingFromSF.join(", ")}</b>.
          </div>
        )}
        {/* Tiles */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(12,minmax(0,1fr))",gap:10,marginBottom:16}}>
          <div onClick={()=>{setSfTileFilter(null);}}
            style={{background:!sfTileFilter?"#29355D":"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",
              borderTop:"3px solid #29355D",cursor:"pointer",transition:"all .15s"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:!sfTileFilter?"rgba(255,255,255,.7)":"#808080",fontWeight:500,marginBottom:4}}>Retention</div>
            <div style={{fontSize:22,fontWeight:600,color:!sfTileFilter?"#fff":retCol(overallRet),lineHeight:1,marginBottom:4}}>{fmtPct(overallRet)}</div>
            <div style={{fontSize:12,color:!sfTileFilter?"rgba(255,255,255,.6)":"#808080"}}>goal 91%</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #5378FC"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Beginning Book</div>
            <div style={{fontSize:22,fontWeight:600,color:"#5378FC",lineHeight:1,marginBottom:4}}>{fmt$(totalBoq)}</div>
            <div style={{fontSize:12,color:"#808080"}}>{sfData.length} CSMs</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #29355D"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Current SaaS</div>
            <div style={{fontSize:22,fontWeight:600,color:"#29355D",lineHeight:1,marginBottom:4}}>{fmt$(totalCur)}</div>
            <div style={{fontSize:12,color:"#808080"}}>Fresh SF pull</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #6366f1"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Accounts Assigned</div>
            <div style={{fontSize:22,fontWeight:600,color:"#6366f1",lineHeight:1,marginBottom:4}}>{totalAcctsSF}</div>
            <div style={{fontSize:12,color:"#808080"}}>{avgAcctsSF} avg / CSM</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #0891b2"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>In Cadence</div>
            <div style={{fontSize:22,fontWeight:600,color:"#0891b2",lineHeight:1,marginBottom:4}}>{totalCadenceAccts}</div>
            <div style={{fontSize:12,color:"#808080"}}>{totalAcctsSF>0?Math.round(totalCadenceAccts/totalAcctsSF*100)+"% of book":"unique accounts"}</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #d97706"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Open Onboarding</div>
            <div style={{fontSize:22,fontWeight:600,color:"#d97706",lineHeight:1,marginBottom:4}}>{totalOnboardingAccts}</div>
            <div style={{fontSize:12,color:"#808080"}}>CER not yet completed</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #16a34a"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Active</div>
            <div style={{fontSize:22,fontWeight:600,color:"#16a34a",lineHeight:1,marginBottom:4}}>{totalActiveAccts}</div>
            <div style={{fontSize:12,color:"#808080"}}>{totalAcctsSF>0?Math.round(totalActiveAccts/totalAcctsSF*100)+"% of book":"in cadence or CER"}</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:"0 0 10px 10px",padding:"12px 14px",borderTop:"3px solid #94a3b8"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:4}}>Reactive</div>
            <div style={{fontSize:22,fontWeight:600,color:"#64748b",lineHeight:1,marginBottom:4}}>{totalReactiveAccts}</div>
            <div style={{fontSize:12,color:"#808080"}}>{totalAcctsSF>0?Math.round(totalReactiveAccts/totalAcctsSF*100)+"% of book":"in neither"}</div>
          </div>
          {tileBtn("Increases",fmt$(totalIncrease),sfData.reduce((s,c)=>s+c.increaseCount,0)+" accounts","#16a34a","increase")}
          {tileBtn("Decreases",fmt$(totalDecrease),sfData.reduce((s,c)=>s+c.decreaseCount,0)+" accounts","#dc2626","decrease")}
          {tileBtn("Cancelled",fmt$(totalCancelled),sfData.reduce((s,c)=>s+c.cancelledCount,0)+" accounts","#d97706","cancelled")}
          {tileBtn("Added",fmt$(totalAdded),sfData.reduce((s,c)=>s+c.addedCount,0)+" accounts","#7c3aed","added")}
        </div>

        {/* Table header */}
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
          <div style={{fontSize:13,color:"#808080",fontWeight:500,textTransform:"uppercase",letterSpacing:"0.05em"}}>
            CSM Retention (SF Preview) — Click name to expand
          </div>
        </div>

        {/* CSM table */}
        <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.1)"}}>
                {thSort("name","CSM","left")}
                {thSort("acctsAssigned","Accounts Assigned")}
                {thSort("boq","BOQ")}
                {thSort("cur","Current SaaS")}
                {thSort("increaseMrr","Increase")}
                {thSort("decreaseMrr","Decrease")}
                {thSort("cancelledMrr","Cancelled")}
                {thSort("addedMrr","Added")}
                {thSort("retPct","Retention %")}
                {thSort("cadenceAccts","In Cadence")}
                {thSort("onboardingAccts","Open Onboarding")}
                {thSort("activeAccts","Active")}
                {thSort("reactiveAccts","Reactive")}
              </tr>
            </thead>
            <tbody>
              {sortedCSMs.map(g => {
                const isExp = sfExpanded===g.name;
                const sortedAccts = [...g.rows].sort((a,b)=>a.acct.localeCompare(b.acct));
                return (
                  <React.Fragment key={g.name}>
                    <tr onClick={()=>setSfExpanded(isExp?null:g.name)}
                      style={{cursor:"pointer",background:isExp?"rgba(41,53,93,.03)":"#fff",borderBottom:"0.5px solid rgba(41,53,93,.06)"}}>
                      <td style={{padding:"10px 10px",fontWeight:600,color:"#29355D"}}>
                        <span style={{marginRight:6,fontSize:12,color:"#808080"}}>{isExp?"▼":"▶"}</span>
                        {dispName(g.name)}
                      </td>
                      <td style={{padding:"10px",textAlign:"right",color:"#29355D",fontWeight:500}}>{g.acctsAssigned}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#5378FC",fontWeight:500}}>{fmt$(g.boq)}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#29355D",fontWeight:600}}>{fmt$(g.cur)}</td>
                      <td style={{padding:"10px",textAlign:"right",color:g.increaseMrr>0?"#16a34a":"#aaa"}}>{g.increaseMrr>0?"+"+fmt$(g.increaseMrr):"--"}</td>
                      <td style={{padding:"10px",textAlign:"right",color:g.decreaseMrr>0?"#dc2626":"#aaa"}}>{g.decreaseMrr>0?"-"+fmt$(g.decreaseMrr):"--"}</td>
                      <td style={{padding:"10px",textAlign:"right",color:g.cancelledMrr>0?"#d97706":"#aaa"}}>{g.cancelledMrr>0?"-"+fmt$(g.cancelledMrr):"--"}</td>
                      <td style={{padding:"10px",textAlign:"right",color:g.addedMrr>0?"#7c3aed":"#aaa"}}>{g.addedMrr>0?"+"+fmt$(g.addedMrr):"--"}</td>
                      <td style={{padding:"10px",textAlign:"right"}}>
                        <span style={{color:retCol(g.retPct),fontWeight:600}}>{fmtPct(g.retPct)}</span>
                        <div style={{height:4,background:"#ECEEF1",borderRadius:2,overflow:"hidden",marginTop:3,width:80,marginLeft:"auto"}}>
                          <div style={{width:Math.min((g.retPct||0)*100,120).toFixed(1)+"%",height:"100%",background:retCol(g.retPct),borderRadius:2}}/>
                        </div>
                      </td>
                      <td style={{padding:"10px",textAlign:"right",color:"#0891b2",fontWeight:500}}>{g.cadenceAccts}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#d97706",fontWeight:500}}>{g.onboardingAccts}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#16a34a",fontWeight:500}}>{g.activeAccts}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#64748b",fontWeight:500}}>{g.reactiveAccts}</td>
                    </tr>
                    {isExp&&(
                      <tr style={{background:"rgba(41,53,93,.02)"}}>
                        <td colSpan={13} style={{padding:0}}>
                          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                            <thead>
                              <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                                {["Account","EID","BOQ","Current SaaS","Change","Status"].map((h,i)=>(
                                  <th key={h} style={{padding:"6px 10px 6px "+(i===0?"24px":"10px"),textAlign:i>1?"right":"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>{h}</th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {sortedAccts.map((r,i)=>{
                                const statusCol = r.status==="Increase"?"#16a34a":r.status==="Decrease"?"#dc2626":r.status==="Lost"?"#d97706":r.status==="Added"?"#7c3aed":"#808080";
                                return (
                                  <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                                    <td style={{padding:"7px 10px 7px 24px",color:"#29355D",fontWeight:500}}>{r.acct||"—"}</td>
                                    <td style={{padding:"7px 10px",color:"#808080",fontFamily:"monospace",fontSize:12}}>{r.eid||"—"}</td>
                                    <td style={{padding:"7px 10px",textAlign:"right",color:"#5378FC"}}>{fmt$(r.boq)}</td>
                                    <td style={{padding:"7px 10px",textAlign:"right",color:"#29355D",fontWeight:500}}>{fmt$(r.cur)}</td>
                                    <td style={{padding:"7px 10px",textAlign:"right",color:r.delta>=0?"#16a34a":"#dc2626"}}>{fmtNet(r.delta)}</td>
                                    <td style={{padding:"7px 10px",textAlign:"right"}}>
                                      <span style={{fontSize:12,padding:"1px 7px",borderRadius:20,background:statusCol+"22",color:statusCol,fontWeight:500}}>{r.status}</span>
                                    </td>
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  const renderMonthlyBreakout = () => {
    const fmt$   = n => n==null?"--":"$"+Math.abs(n).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtPct = p => p==null?"--":(p*100).toFixed(1)+"%";
    const retCol = r => r==null?"#808080":r>=0.91?"#16a34a":r>=0.85?"#d97706":"#dc2626";

    if (!billingSummaryRaw || billingSummaryRaw.length===0) return (
      <div style={{...S.card,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>📅</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Current Quarter Monthly Breakout — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the "Q3 BoB Summary" sheet is populated and published to populate this view.</div>
      </div>
    );

    const lfSwap = raw => {
      const s = String(raw||"").trim();
      if (!s) return "";
      if (s.includes(",")) {
        const [last, first] = s.split(",", 2);
        return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
      }
      return s;
    };

    // Straight from the source sheet's own pre-computed per-CSM figures —
    // no re-derivation here. This view exists specifically so retention can
    // be checked against the source's own numbers directly, independent of
    // whatever the Billing tab's account-level classification computes.
    let rows = billingSummaryRaw.map(r => {
      const csmRaw = String(r["CSM Name"]||"").trim();
      if (!csmRaw) return null; // drops the GRAND TOTAL row (blank CSM Name)
      const pf = v => { const n = parseFloat(String(v??"").replace(/[$,%]/g,"")); return isNaN(n) ? null : n; };
      // The sheet stores retention as a percentage number (e.g. 92.819
      // meaning 92.819%), not a decimal fraction (0.92819) — fmtPct expects
      // a fraction (it multiplies by 100 itself), so divide here once.
      // The export has stored retention both as a percent number (15.766) and as a fraction (0.15766), so decide
      // per value: a "%" sign always means percent; otherwise use whichever reading is closest to revenue ÷ BoQ.
      const pfRet = (v, rev, base) => {
        const n = pf(v); if (n==null) return null;
        if (String(v).includes("%")) return n/100;
        const expect = (rev!=null && base>0) ? rev/base : null;
        if (expect==null) return n>3 ? n/100 : n;
        return Math.abs(n-expect) <= Math.abs(n/100-expect) ? n : n/100;
      };
      const coachRaw = String(r["CSM Coach"]||"").trim();
      const csm = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      const boqV = pf(r["Beginning of Quarter"]) || 0;
      const m1V = pf(r["Month 1"]), m2V = pf(r["Month 2 Revenue"]), m3V = pf(r["Month 3 Revenue"]);
      return {
        csm, coach: coachRaw,
        boq: boqV,
        m1: m1V, m1Ret: pfRet(r["Month 1 Retention %"], m1V, boqV),
        m2: m2V, m2Ret: pfRet(r["Month 2 Retention"], m2V, boqV),
        m3: m3V, m3Ret: pfRet(r["Month 3 Retention"], m3V, boqV),
      };
    }).filter(Boolean);

    if (filterCoach) rows = rows.filter(r => (lk(r.csm)||{}).c===filterCoach);
    else if (managerCoaches) rows = rows.filter(r => managerCoaches.includes((lk(r.csm)||{}).c));
    if (filterCSM) rows = rows.filter(r => r.csm===filterCSM);

    // Increase/Decrease/Cancel breakdown — separate source, same source
    // sheet's own pre-computed figures (Increase is positive, Decrease and
    // Cancel are negative or blank/zero). Keyed by CSM and merged onto the
    // rows above so the table can show it per row without a second fetch
    // round-trip anywhere else in the view.
    const movementByCsm = {};
    (billingMovementRaw||[]).forEach(r => {
      const csmRaw = String(r["CSM Name"]||"").trim();
      if (!csmRaw) return; // drops per-coach and GRAND TOTAL subtotal rows
      const pf = v => { const n = parseFloat(String(v??"").replace(/[$,]/g,"")); return isNaN(n) ? 0 : n; };
      const csm = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
      movementByCsm[csm] = {
        m1Inc: pf(r["Month 1 Increase"]), m1Dec: pf(r["Month 1 Decrease"]), m1Can: pf(r["Month 1 Cancel"]),
        m2Inc: pf(r["Month 2 Increase"]), m2Dec: pf(r["Month 2 Decrease"]), m2Can: pf(r["Month 2 Cancel"]),
        m3Inc: pf(r["Month 3 Increase"]), m3Dec: pf(r["Month 3 Decrease"]), m3Can: pf(r["Month 3 Cancel"]),
      };
    });
    const emptyMovement = {m1Inc:0,m1Dec:0,m1Can:0,m2Inc:0,m2Dec:0,m2Can:0,m3Inc:0,m3Dec:0,m3Can:0};
    rows = rows.map(r => ({...r, mv: movementByCsm[r.csm] || emptyMovement}));

    const movTotal = rows.reduce((s,r) => {
      Object.keys(emptyMovement).forEach(k => s[k] = (s[k]||0) + r.mv[k]);
      return s;
    }, {});

    const totalBoq = rows.reduce((s,r)=>s+r.boq,0);
    const totalM1  = rows.reduce((s,r)=>s+(r.m1||0),0);
    const totalM2  = rows.reduce((s,r)=>s+(r.m2||0),0);
    const totalM3  = rows.reduce((s,r)=>s+(r.m3||0),0);
    // Domo's definitions: Month 1 = BoQ-weighted per-CSM figure; Months 2 and 3 = that month's revenue ÷ Month 1 revenue.
    const m1w = rows.filter(r=>r.m1Ret!=null && r.boq>0);
    const m1wb = m1w.reduce((s,r)=>s+r.boq,0);
    const m1RetAgg = m1wb>0 ? m1w.reduce((s,r)=>s+r.m1Ret*r.boq,0)/m1wb : (totalBoq>0 ? totalM1/totalBoq : null);
    const m2RetAgg = totalM1>0 ? totalM2/totalM1 : null;
    const m3RetAgg = totalM1>0 ? totalM3/totalM1 : null;

    const sorted = [...rows].sort((a,b) => {
      const av = a[billingMonthlySort]??-999, bv = b[billingMonthlySort]??-999;
      const cmp = typeof av==="string" ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase()) : av-bv;
      return billingMonthlySortDir==="asc" ? cmp : -cmp;
    });
    const thSort = (col,label) => (
      <th onClick={()=>{ if(billingMonthlySort===col) setBillingMonthlySortDir(d=>d==="asc"?"desc":"asc"); else { setBillingMonthlySort(col); setBillingMonthlySortDir("asc"); } }}
        style={{padding:"8px 10px",textAlign:"right",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
        {label} {billingMonthlySort===col?(billingMonthlySortDir==="asc"?"↑":"↓"):""}
      </th>
    );

    return (
      <div>
        <div style={{fontSize:12,color:"#808080",marginBottom:14}}>
          Straight from the source's own pre-computed per-month figures — Month 3 is still in progress, so its retention will look artificially low until the month closes out.
        </div>
        {isNewellScope && keapIdcDiag && (() => {
          const d = keapIdcDiag;
          const has = m => d.cols.filter(c => new RegExp("^month\\s*"+m+"\\s","i").test(c));
          const derivedM = d.derived || [];
          const missing = [1,2,3].filter(m => has(m).length===0 && !derivedM.includes(m));
          const bad = d.rows===0 || (d.cols.length===0 && derivedM.length===0);
          return (
            <div style={{fontSize:12,color:bad?"#92400e":"#808080",background:bad?"rgba(217,119,6,.08)":"rgba(41,53,93,.04)",borderRadius:8,padding:"7px 12px",marginBottom:14,lineHeight:1.55}}>
              <b>Keap Quarter I/D/C tab:</b> {d.rows} account row{d.rows===1?"":"s"} loaded
              {d.rows===0 && <> — nothing came back. Check the tab is published to the web.</>}
              {d.rows>0 && d.cols.length===0 && derivedM.length===0 && <> — no "Month N Increase / Decrease / Cancel" columns found, so Increase / Decrease / Cancel show $0. Columns found: {d.headers.join(" | ")}</>}
              {d.rows>0 && derivedM.length>0 && <> · <b>Month {derivedM.join(", ")} worked out from the account rows</b> (revenue vs the month before; ties to the Summary tab)</>}
              {d.rows>0 && d.cols.length>0 && <> · movement columns read: {d.cols.join(", ")}{missing.length>0 && <> · <b>no columns for Month {missing.join(", ")}</b> (those months show $0)</>}</>}
            </div>
          );
        })()}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:10,marginBottom:16}}>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Beginning</div>
            <div style={{fontSize:25,fontWeight:600,color:"#5378FC",lineHeight:1}}>{fmt$(totalBoq)}</div>
          </div>
          {[["Month 1",totalM1,m1RetAgg],["Month 2",totalM2,m2RetAgg],["Month 3",totalM3,m3RetAgg]].map(([label,total,ret])=>(
            <div key={label} style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
              <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>{label}</div>
              <div style={{fontSize:25,fontWeight:600,color:"#29355D",lineHeight:1}}>{fmt$(total)}</div>
              <div style={{fontSize:13,fontWeight:600,color:retCol(ret),marginTop:4}}>{fmtPct(ret)} retention</div>
            </div>
          ))}
        </div>

        {/* Increase / Decrease / Cancel breakdown, per month */}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:16,marginBottom:16}}>
          {[["Month 1","m1Inc","m1Dec","m1Can"],["Month 2","m2Inc","m2Dec","m2Can"],["Month 3","m3Inc","m3Dec","m3Can"]].map(([label,incK,decK,canK])=>(
            <div key={label} style={S.card}>
              <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:10}}>{label}</div>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
                <span style={{fontSize:12,color:"#166534"}}>Increase</span>
                <span style={{fontSize:13,fontWeight:600,color:"#16a34a"}}>+{fmt$(movTotal[incK])}</span>
              </div>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
                <span style={{fontSize:12,color:"#991b1b"}}>Decrease</span>
                <span style={{fontSize:13,fontWeight:600,color:"#dc2626"}}>-{fmt$(Math.abs(movTotal[decK]))}</span>
              </div>
              <div style={{display:"flex",justifyContent:"space-between"}}>
                <span style={{fontSize:12,color:"#92400e"}}>Cancel</span>
                <span style={{fontSize:13,fontWeight:600,color:"#d97706"}}>-{fmt$(Math.abs(movTotal[canK]))}</span>
              </div>
            </div>
          ))}
        </div>

        <div style={S.card}>
          <div style={{fontSize:12,color:"#808080",marginBottom:10}}>Click a CSM to see their Increase / Decrease / Cancel breakdown by month.</div>
          <div style={{overflowX:"auto"}}>
            <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
              <thead><tr>
                <th onClick={()=>{ if(billingMonthlySort==="csm") setBillingMonthlySortDir(d=>d==="asc"?"desc":"asc"); else { setBillingMonthlySort("csm"); setBillingMonthlySortDir("asc"); } }}
                  style={{padding:"8px 10px 8px 0",textAlign:"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                  CSM {billingMonthlySort==="csm"?(billingMonthlySortDir==="asc"?"↑":"↓"):""}
                </th>
                {thSort("boq","BoQ")}
                {thSort("m1","Month 1")}{thSort("m1Ret","M1 Ret")}
                {thSort("m2","Month 2")}{thSort("m2Ret","M2 Ret")}
                {thSort("m3","Month 3")}{thSort("m3Ret","M3 Ret")}
              </tr></thead>
              <tbody>
                {sorted.map(r=>{
                  const isExp = billingMonthlyExpanded===r.csm;
                  return (
                  <React.Fragment key={r.csm}>
                  <tr onClick={()=>setBillingMonthlyExpanded(isExp?null:r.csm)} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)",cursor:"pointer",background:isExp?"rgba(83,120,252,.04)":undefined}}>
                    <td style={{padding:"8px 10px 8px 0",fontWeight:500,color:"#29355D"}}>{isExp?"▾":"▸"} {dispName(r.csm)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right"}}>{fmt$(r.boq)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right"}}>{fmt$(r.m1)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right",fontWeight:600,color:retCol(r.m1Ret)}}>{fmtPct(r.m1Ret)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right"}}>{fmt$(r.m2)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right",fontWeight:600,color:retCol(r.m2Ret)}}>{fmtPct(r.m2Ret)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right"}}>{fmt$(r.m3)}</td>
                    <td style={{padding:"8px 10px",textAlign:"right",fontWeight:600,color:retCol(r.m3Ret)}}>{fmtPct(r.m3Ret)}</td>
                  </tr>
                  {isExp && (
                    <tr>
                      <td colSpan={8} style={{padding:"12px 16px",background:"rgba(41,53,93,.02)"}}>
                        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:16}}>
                          {[["Month 1","m1Inc","m1Dec","m1Can"],["Month 2","m2Inc","m2Dec","m2Can"],["Month 3","m3Inc","m3Dec","m3Can"]].map(([label,incK,decK,canK])=>(
                            <div key={label}>
                              <div style={{fontSize:11,fontWeight:600,color:"#808080",textTransform:"uppercase",marginBottom:6}}>{label}</div>
                              <div style={{display:"flex",justifyContent:"space-between",fontSize:12,marginBottom:3}}>
                                <span style={{color:"#166534"}}>Increase</span><span style={{fontWeight:600,color:"#16a34a"}}>+{fmt$(r.mv[incK])}</span>
                              </div>
                              <div style={{display:"flex",justifyContent:"space-between",fontSize:12,marginBottom:3}}>
                                <span style={{color:"#991b1b"}}>Decrease</span><span style={{fontWeight:600,color:"#dc2626"}}>-{fmt$(Math.abs(r.mv[decK]))}</span>
                              </div>
                              <div style={{display:"flex",justifyContent:"space-between",fontSize:12}}>
                                <span style={{color:"#92400e"}}>Cancel</span><span style={{fontWeight:600,color:"#d97706"}}>-{fmt$(Math.abs(r.mv[canK]))}</span>
                              </div>
                            </div>
                          ))}
                        </div>
                      </td>
                    </tr>
                  )}
                  </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  };

  // ── Q3 FINAL BoB — product-line detail from the Domo "CSM B o B - Detail Table" ──
  // Beginning vs End of Quarter only (no monthly columns). Same Increase / Decrease /
  // Cancelled breakout as the Q3 BoB (Billing) tab so coaches can review each account
  // and raise challenges through their own form.
  const renderQ3Final = () => {
    const fmt$   = n => n==null?"--":"$"+Math.abs(n).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtNet = n => (n>=0?"+":"-")+fmt$(n);
    const fmtPct = p => p==null?"--":(p*100).toFixed(1)+"%";
    const retCol = r => r==null?"#808080":r>=0.91?"#16a34a":r>=0.85?"#d97706":"#dc2626";
    const netCol = n => n>=0.005?"#16a34a":n<=-0.005?"#dc2626":"#808080";

    if (!q3FinalRows || q3FinalRows.length===0) return (
      <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>✅</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Q3 Final BoB — waiting on data</div>
        <div style={{fontSize:12}}>Paste the "CSM B o B - Detail Table" report into its sheet tab, publish it to the web as CSV, and set the gid in CSV_Q3_FINAL.</div>
      </div>
    );

    const scopedRows = q3FinalRows.filter(r => {
      const i = lkHist(norm(r.csm)) || lkHist(r.csm);
      if (managerCoaches && !(i && managerCoaches.includes(i.c))) return false;
      if (filterCoach && (i && i.c) !== filterCoach) return false;
      if (filterCSM && norm(r.csm) !== filterCSM && r.csm !== filterCSM) return false;
      return true;
    });

    const totalBoq = scopedRows.reduce((s,r)=>s+r.boq,0);
    const totalEoq = scopedRows.reduce((s,r)=>s+r.eoq,0);
    const totalRet = totalBoq>0 ? totalEoq/totalBoq : null;
    const byStatus = s => scopedRows.filter(r=>r.status===s);
    const netOf = rows => rows.reduce((s,r)=>s+r.net,0);
    const tiles = [
      {k:"Added",     l:"Added",     desc:"New accounts with no revenue at the start of the quarter", col:"#6d28d9", bg:"rgba(124,58,237,.06)"},
      {k:"Increase",  l:"Increase",  desc:"Existing accounts whose revenue grew", col:"#166534", bg:"rgba(22,163,74,.06)"},
      {k:"Decrease",  l:"Decrease",  desc:"Existing accounts whose revenue dropped", col:"#991b1b", bg:"rgba(220,38,38,.06)"},
      {k:"Cancelled", l:"Cancelled", desc:"Accounts with revenue at the start and none at the end", col:"#92400e", bg:"rgba(217,119,6,.06)"},
      {k:"No Change", l:"No change", desc:"Accounts whose revenue held steady", col:"#5f5e5a", bg:"rgba(41,53,93,.05)"},
    ];

    // ── Per-CSM rollup ──
    const byCsm = {};
    scopedRows.forEach(r => {
      if (!byCsm[r.csm]) byCsm[r.csm] = {name:r.csm, boq:0, eoq:0, accts:0, incCount:0, incNet:0, decCount:0, decNet:0, canCount:0, canNet:0, addCount:0, addNet:0};
      const g = byCsm[r.csm];
      g.boq+=r.boq; g.eoq+=r.eoq; if (r.status!=="Adjustment") g.accts++;
      if (r.status==="Increase") { g.incCount++; g.incNet+=r.net; }
      if (r.status==="Decrease") { g.decCount++; g.decNet+=r.net; }
      if (r.status==="Cancelled") { g.canCount++; g.canNet+=r.net; }
      if (r.status==="Added") { g.addCount++; g.addNet+=r.net; }
    });
    const csmRows = Object.values(byCsm).map(g => ({...g, net:g.eoq-g.boq, ret:g.boq>0?g.eoq/g.boq:null}));
    const sortedCsmRows = [...csmRows].sort((a,b) => {
      const av = a[q3fSort.col]??-999999, bv = b[q3fSort.col]??-999999;
      const cmp = typeof av==="string"||typeof bv==="string" ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase()) : av-bv;
      return q3fSort.dir==="asc" ? cmp : -cmp;
    });
    const thSortF = (col,label,align="right") => (
      <th onClick={()=>setQ3fSort(s=>({col, dir:s.col===col?(s.dir==="asc"?"desc":"asc"):(col==="name"?"asc":"desc")}))}
        style={{padding:"8px 10px",textAlign:align,fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
        {label} {q3fSort.col===col?(q3fSort.dir==="asc"?"↑":"↓"):""}
      </th>
    );

    // ── Product lines behind one account ──
    const lineTable = (r, indent) => (
      <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,background:"rgba(41,53,93,.03)"}}>
        <thead>
          <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
            {["Product family","Product","Beginning","End","Net","Change"].map(h=>(
              <th key={h} style={{padding:"5px 12px 5px "+indent+"px",textAlign:h==="Product family"||h==="Product"?"left":"right",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500}}>{h}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {r.lines.map((l,i)=>(
            <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
              <td style={{padding:"5px 12px 5px "+indent+"px",color:"#29355D"}}>{l.l2||"--"}</td>
              <td style={{padding:"5px 12px",color:"#29355D"}}>{l.l3||"--"}</td>
              <td style={{padding:"5px 12px",textAlign:"right",color:"#5378FC"}}>{fmt$(l.boq)}</td>
              <td style={{padding:"5px 12px",textAlign:"right"}}>{fmt$(l.eoq)}</td>
              <td style={{padding:"5px 12px",textAlign:"right",fontWeight:600,color:netCol(l.net)}}>{Math.abs(l.net)<0.005?"--":fmtNet(l.net)}</td>
              <td style={{padding:"5px 12px",textAlign:"right",fontSize:11,color:l.kind==="Cancelled"?"#92400e":l.kind==="Decrease"?"#991b1b":l.kind==="Increase"?"#166534":l.kind==="New"?"#6d28d9":"#808080"}}>{l.kind}</td>
            </tr>
          ))}
        </tbody>
      </table>
    );

    // ── Account list (used for the status tiles, the search box, and each CSM's expand) ──
    const acctTable = (rows, showCsm, indent) => (
      <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
        <thead>
          <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
            {(showCsm?["CSM","Account","EID","Beginning","End","Net","Status"]:["Account","EID","Beginning","End","Net","Status"]).map(h=>(
              <th key={h} style={{padding:"6px 12px 6px "+((h===(showCsm?"CSM":"Account"))?indent:12)+"px",textAlign:(h==="CSM"||h==="Account")?"left":"right",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,position:"sticky",top:0,background:"#fff"}}>{h}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map(r=>{
            const open = q3fAcct===r.eid;
            const sc = r.status==="Cancelled"?"#92400e":r.status==="Decrease"?"#991b1b":r.status==="Increase"?"#166534":r.status==="Added"?"#6d28d9":"#808080";
            return (
              <React.Fragment key={r.eid}>
                <tr onClick={()=>setQ3fAcct(open?null:r.eid)} style={{cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.04)",background:open?"rgba(41,53,93,.03)":"transparent"}}>
                  {showCsm && <td style={{padding:"6px 12px 6px "+indent+"px",color:"#29355D",whiteSpace:"nowrap"}}>{dispName(r.csm)}</td>}
                  <td style={{padding:showCsm?"6px 12px":"6px 12px 6px "+indent+"px",color:"#29355D"}}>{open?"▾ ":"▸ "}{r.account}</td>
                  <td style={{padding:"6px 12px",textAlign:"right",fontFamily:"monospace",fontSize:11,color:"#808080"}}>{r.eid}</td>
                  <td style={{padding:"6px 12px",textAlign:"right",color:"#5378FC"}}>{fmt$(r.boq)}</td>
                  <td style={{padding:"6px 12px",textAlign:"right",fontWeight:500}}>{fmt$(r.eoq)}</td>
                  <td style={{padding:"6px 12px",textAlign:"right",fontWeight:600,color:netCol(r.net)}}>{Math.abs(r.net)<0.005?"--":fmtNet(r.net)}</td>
                  <td style={{padding:"6px 12px",textAlign:"right",fontSize:11,color:sc,fontWeight:500}}>{r.status}</td>
                </tr>
                {open && <tr><td colSpan={showCsm?7:6} style={{padding:0}}>{lineTable(r, indent+16)}</td></tr>}
              </React.Fragment>
            );
          })}
        </tbody>
      </table>
    );

    const q = q3fSearch.trim().toLowerCase();
    const listRows = (q3fStatus || q)
      ? scopedRows.filter(r => (!q3fStatus || r.status===q3fStatus) && (!q || r.account.toLowerCase().includes(q) || r.eid.toLowerCase().includes(q) || r.csm.toLowerCase().includes(q)))
          .sort((a,b)=>Math.abs(b.net)-Math.abs(a.net))
      : [];

    return (
      <div>
        {/* Headline retention */}
        <div style={{display:"grid",gridTemplateColumns:"1.3fr 1fr 1fr 1fr",gap:10,marginBottom:14}}>
          <div style={{background:"#141A3D",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"rgba(255,255,255,.6)",fontWeight:500,marginBottom:6}}>Q3 final retention</div>
            <div style={{fontSize:30,fontWeight:600,color:"#fff",lineHeight:1}}>{fmtPct(totalRet)}</div>
            <div style={{fontSize:13,color:"rgba(255,255,255,.55)",marginTop:6}}>{fmt$(totalEoq)} end of quarter ÷ {fmt$(totalBoq)} beginning</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Beginning</div>
            <div style={{fontSize:25,fontWeight:600,color:"#5378FC",lineHeight:1}}>{fmt$(totalBoq)}</div>
            <div style={{fontSize:13,color:"#808080",marginTop:6}}>{csmRows.length} CSMs</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>End of quarter</div>
            <div style={{fontSize:25,fontWeight:600,color:"#29355D",lineHeight:1}}>{fmt$(totalEoq)}</div>
            <div style={{fontSize:13,color:"#808080",marginTop:6}}>{scopedRows.filter(r=>r.status!=="Adjustment").length} accounts</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Net</div>
            <div style={{fontSize:25,fontWeight:600,color:netCol(totalEoq-totalBoq),lineHeight:1}}>{fmtNet(totalEoq-totalBoq)}</div>
          </div>
        </div>

        {/* Status tiles */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:8,marginBottom:14}}>
          {tiles.map(t=>{
            const rows = byStatus(t.k);
            const isActive = q3fStatus===t.k;
            return (
              <div key={t.k} onClick={()=>setQ3fStatus(isActive?null:t.k)}
                style={{background:t.bg,borderRadius:8,padding:"12px 14px",textAlign:"center",cursor:"pointer",border:isActive?"2px solid "+t.col:"2px solid transparent",transition:"border-color .15s"}}>
                {t.k!=="No Change"
                  ? <div style={{fontSize:24,fontWeight:600,color:t.col}}>{fmtNet(netOf(rows))}</div>
                  : <div style={{fontSize:24,fontWeight:600,color:t.col}}>{rows.length}</div>}
                <div style={{fontSize:13,color:t.col}}>{t.l}{t.k!=="No Change" && <span style={{opacity:.7}}> · {rows.length} accounts</span>}</div>
                <div style={{fontSize:13,color:t.col,opacity:.6,marginTop:4,lineHeight:1.3}}>{t.desc}</div>
              </div>
            );
          })}
        </div>

        {/* Search */}
        <div style={{marginBottom:14,display:"flex",gap:8,alignItems:"center"}}>
          <input value={q3fSearch} onChange={e=>setQ3fSearch(e.target.value)} placeholder="Search by account name, EID, or CSM…"
            style={{flex:1,maxWidth:380,padding:"7px 12px",fontSize:12,border:"0.5px solid rgba(41,53,93,.2)",borderRadius:8,outline:"none",color:"#29355D"}}/>
          {q3fSearch && <button onClick={()=>setQ3fSearch("")} style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"}}>Clear ×</button>}
        </div>

        {(q3fStatus || q) && (
          <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",marginBottom:14}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
              <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{q3fStatus?q3fStatus+" accounts":"Search results"} ({listRows.length}) <span style={{fontWeight:400,color:"#808080"}}>· click an account for its product lines</span></div>
              <button onClick={()=>{setQ3fStatus(null);setQ3fSearch("");}} style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"}}>Clear ×</button>
            </div>
            <div style={{overflowX:"auto",maxHeight:460,overflowY:"auto"}}>{acctTable(listRows.slice(0,500), true, 12)}</div>
            {listRows.length>500 && <div style={{padding:"8px 16px",fontSize:12,color:"#808080"}}>Showing the 500 largest of {listRows.length} — narrow with the search box.</div>}
          </div>
        )}

        {/* Per-CSM table */}
        <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",marginBottom:14}}>
          <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.1)"}}>
                {thSortF("name","CSM","left")}
                {thSortF("accts","Accounts")}
                {thSortF("boq","Beginning")}
                {thSortF("eoq","End")}
                {thSortF("ret","Retention")}
                {thSortF("incNet","Increase")}
                {thSortF("decNet","Decrease")}
                {thSortF("canNet","Cancelled")}
                {thSortF("addNet","Added")}
              </tr>
            </thead>
            <tbody>
              {sortedCsmRows.map(g=>{
                const open = q3fExpanded===g.name;
                const cell = (cnt,net,col) => (
                  <td style={{padding:"10px",textAlign:"right",color:cnt?col:"#aaa",whiteSpace:"nowrap"}}>
                    {cnt?<><span style={{fontWeight:600}}>{fmtNet(net)}</span><span style={{opacity:.7}}> · {cnt}</span></>:"--"}
                  </td>
                );
                return (
                  <React.Fragment key={g.name}>
                    <tr onClick={()=>setQ3fExpanded(open?null:g.name)} style={{cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                      <td style={{padding:"10px",fontWeight:600,color:"#29355D",whiteSpace:"nowrap"}}>{open?"▾ ":"▸ "}{dispName(g.name)}</td>
                      <td style={{padding:"10px",textAlign:"right"}}>{g.accts}</td>
                      <td style={{padding:"10px",textAlign:"right",color:"#5378FC"}}>{fmt$(g.boq)}</td>
                      <td style={{padding:"10px",textAlign:"right"}}>{fmt$(g.eoq)}</td>
                      <td style={{padding:"10px",textAlign:"right",fontWeight:600,color:retCol(g.ret)}}>{fmtPct(g.ret)}</td>
                      {cell(g.incCount,g.incNet,"#166534")}
                      {cell(g.decCount,g.decNet,"#991b1b")}
                      {cell(g.canCount,g.canNet,"#92400e")}
                      {cell(g.addCount,g.addNet,"#6d28d9")}
                    </tr>
                    {open && (
                      <tr style={{background:"rgba(41,53,93,.02)"}}>
                        <td colSpan={9} style={{padding:0}}>
                          {acctTable(scopedRows.filter(r=>r.csm===g.name).filter(r=>r.status!=="No Change").sort((a,b)=>a.net-b.net), false, 44)}
                          <div style={{padding:"6px 44px",fontSize:12,color:"#808080"}}>
                            {scopedRows.filter(r=>r.csm===g.name&&r.status==="No Change").length} unchanged accounts not shown — use the search box to find one.
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
          </div>
        </div>
        <div style={{fontSize:12,color:"#808080",lineHeight:1.5}}>
          Retention = end of quarter ÷ beginning of quarter and includes revenue from new lines. Each CSM's beginning is tied to the Domo Summary report: where the Detail Table's beginning runs higher, a single \"Beginning adjustment\" line is shown in that CSM's list so the totals match — it is not an account, and every real account stays visible to review. Account status is judged on the account's total across all product lines — a cancelled line replaced by a new line in the same account nets out and is not counted as a cancel.
        </div>
      </div>
    );
  };

  const renderBillingBoB = () => {
    const fmt$   = n => n==null?"--":"$"+Math.abs(n).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
    const fmtPct = p => p==null?"--":(p*100).toFixed(1)+"%";
    const retCol = r => r==null?"#808080":r>=0.91?"#16a34a":r>=0.85?"#d97706":"#dc2626";

    if (!billingDetailRaw || billingDetailRaw.length===0) return (
      <div style={{...S.card,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>📊</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Current Quarter BoB (Billing) — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the "Q3 BoB Detail" sheet is populated and published to populate this view.</div>
      </div>
    );

    const allRows = billingBobRows; // computed once at App() level, memoized

    // ── Scope by coach/manager/CSM filters — identical pattern to the other BoB tabs ──
    const scopedRows = allRows.filter(r => {
      const i = lk(norm(r.csm)) || lk(r.csm);
      if (managerCoaches && !(i && managerCoaches.includes(i.c))) return false;
      if (filterCoach && (i && i.c) !== filterCoach) return false;
      if (filterCSM && norm(r.csm) !== filterCSM && r.csm !== filterCSM) return false;
      return true;
    });

    const totalBoq = scopedRows.reduce((s,r)=>s+r.boq, 0);
    const totalCurrentPaced = scopedRows.reduce((s,r)=>s+r.current, 0);
    const totalQtdConfirmed = scopedRows.reduce((s,r)=>s+r.qtdCurrent, 0);
    const scopedNamesB = new Set(scopedRows.map(r=>r.csm));
    const domoRowsB = parseDomoSummaryRows(billingSummaryRaw);
    const domoAgg = domoRetention(domoRowsB.filter(r=>scopedNamesB.has(r.csm)));
    const qtdRet = domoAgg ? domoAgg.ret : (totalBoq>0 ? totalQtdConfirmed/totalBoq : null);
    const pacedRet = totalBoq>0 ? totalCurrentPaced/totalBoq : null;
    const monthOneOnly = scopedRows.length>0 && scopedRows.every(r=>r.monthOneOnly);
    const pacingRows = scopedRows.filter(r=>r.pacing);
    const pacingDollars = pacingRows.reduce((s,r)=>s+r.current, 0);

    const byStatus = s => scopedRows.filter(r=>r.status===s);
    const addedRows = byStatus("Added"), increaseRows = byStatus("Increase"), decreaseRows = byStatus("Decrease"), lostRows = byStatus("Lost"), noChangeRows = byStatus("No Change");
    const netOf = rows => rows.reduce((s,r)=>s+(r.current-r.boq), 0);

    // Increase / Decrease / Cancel come straight from Domo's movement report (the "Increase/Decrease/Cancel" sheet).
    // That report is line-level; comparing each account's total billing to its beginning amount (what the detail
    // sheet allows) nets lines against each other and misses real movement, so it can't be the source for these.
    const mov = (() => {
      const num = v => { const n = parseFloat(String(v??"").replace(/[$,]/g,"")); return isNaN(n) ? 0 : Math.abs(n); };
      const out = {has:false, inc:0, dec:0, can:0, byCsm:{}};
      [].forEach(r => { // Domo's monthly movement report is no longer used here — Increase/Decrease/Lost come from the account rows below
        const raw = String(r["CSM Name"]||"").trim();
        if (!raw) return;                              // coach / grand-total subtotal rows have no CSM name
        const csm = normalizeSFCsmName(raw);
        const i = lk(csm);
        if (managerCoaches && !(i && managerCoaches.includes(i.c))) return;
        if (filterCoach && (i && i.c) !== filterCoach) return;
        if (filterCSM && csm !== filterCSM && norm(csm) !== filterCSM) return;
        const m = [1,2,3].map(k => ({inc:num(r["Month "+k+" Increase"]), dec:num(r["Month "+k+" Decrease"]), can:num(r["Month "+k+" Cancel"])}));
        const g = {m, inc:m.reduce((t,x)=>t+x.inc,0), dec:-m.reduce((t,x)=>t+x.dec,0), can:-m.reduce((t,x)=>t+x.can,0)};
        out.byCsm[csm] = g; out.has = true;
        out.inc += g.inc; out.dec += g.dec; out.can += g.can;
      });
      return out;
    })();
    const movNet = mov.inc + mov.dec + mov.can;
    // Net / Current / Pacing follow the movement report when it's loaded: beginning + Domo's own movements, with
    // every unbilled account assumed to continue.
    const netShown = mov.has ? movNet : totalCurrentPaced-totalBoq;
    const currentShown = mov.has ? totalBoq+movNet : totalCurrentPaced;
    const pacedRetShown = totalBoq>0 ? currentShown/totalBoq : null;

    // Active/Reactive — same account-coverage engine as My Dashboard, now
    // sourced from this exact billing book, so Accounts Assigned always
    // equals Active + Reactive exactly, no drift between the two.
    const scopedCsmSet = new Set(scopedRows.map(r=>r.csm));
    let totalActive = 0, totalReactive = 0, totalCadenceAccts = 0, totalOnboardingAccts = 0;
    scopedCsmSet.forEach(csm => {
      const cov = acctCoverageByCsm[norm(csm)] || acctCoverageByCsm[csm];
      if (!cov) return;
      totalActive += cov.activeAccts||0; totalReactive += cov.reactiveAccts||0;
      totalCadenceAccts += cov.cadenceAccts||0; totalOnboardingAccts += cov.onboardingAccts||0;
    });

    // ── Per-CSM rollup ──
    const byCsm = {};
    scopedRows.forEach(r => {
      if (!byCsm[r.csm]) byCsm[r.csm] = {name:r.csm, boq:0, current:0, qtdCurrent:0, accts:0, pacingCount:0, increaseCount:0, decreaseCount:0, cancelledCount:0, addedCount:0, movInc:0, movDec:0, movCan:0};
      const g = byCsm[r.csm];
      g.boq+=r.boq; g.current+=r.current; g.qtdCurrent+=r.qtdCurrent; g.accts++;
      if (r.pacing) g.pacingCount++;
      if (r.status==="Increase") { g.increaseCount++; g.movInc += r.current-r.boq; }
      if (r.status==="Decrease") { g.decreaseCount++; g.movDec += r.boq-r.current; }
      if (r.status==="Lost") { g.cancelledCount++; g.movCan += r.boq-r.current; }
      if (r.status==="Added") g.addedCount++;
    });
    const csmRows = Object.values(byCsm).map(g => {
      const cov = acctCoverageByCsm[norm(g.name)] || acctCoverageByCsm[g.name] || {activeAccts:0, reactiveAccts:0, cadenceAccts:0, onboardingAccts:0};
      const mvg = {inc:g.movInc, dec:g.movDec, can:g.movCan};
      // With Domo's movement loaded, a CSM's paced current is simply beginning + Domo's own movements, so the
      // columns add up (BOQ + Increase + Decrease + Cancel = Paced Current). The account rows below are the
      // detail-sheet view of the same movement; a reconciliation line under each CSM shows how the two compare.
      const hasMov = mov.has && !!mov.byCsm[g.name];
      const detailCurrent = g.current;
      if (hasMov) g = {...g, current: g.boq + mvg.inc + mvg.dec + mvg.can, detailCurrent};
      return {...g, movInc:mvg.inc, movDec:mvg.dec, movCan:mvg.can, net:g.current-g.boq, qtdRet: (()=>{ const d = domoRetention(domoRowsB.filter(x=>x.csm===g.name)); return d ? d.ret : (g.boq>0?g.qtdCurrent/g.boq:null); })(), pacedRet: g.boq>0?g.current/g.boq:null,
        activeAccts:cov.activeAccts, reactiveAccts:cov.reactiveAccts, cadenceAccts:cov.cadenceAccts, onboardingAccts:cov.onboardingAccts};
    });

    const sortedCsmRows = [...csmRows].sort((a,b) => {
      const av = a[billingSort.col]??-999, bv = b[billingSort.col]??-999;
      const cmp = typeof av==="string" || typeof bv==="string"
        ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase())
        : av-bv;
      return billingSort.dir==="asc" ? cmp : -cmp;
    });
    const thSortB = (col,label,align="right") => (
      <th onClick={()=>setBillingSort(s=>({col, dir:s.col===col?(s.dir==="asc"?"desc":"asc"):"asc"}))}
        style={{padding:"8px 10px",textAlign:align,fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
        {label} {billingSort.col===col?(billingSort.dir==="asc"?"↑":"↓"):""}
      </th>
    );

    const isExp = billingExpanded;
    const STATUS_ORDER = {Lost:0, Decrease:1, Increase:2, Added:3, "No Change":4};
    const acctVal = (r,col) => col==="account" ? String(r.account||"").toLowerCase()
      : col==="eid" ? String(r.eid||"")
      : col==="status" ? STATUS_ORDER[r.status]
      : col==="basis" ? (r.pacing?1:0)
      : (r[col]==null ? -Infinity : r[col]);              // blank months sort lowest
    const acctCmp = (a,b) => {
      if (!acctSort) return (STATUS_ORDER[a.status]-STATUS_ORDER[b.status]) || (Math.abs(b.current-b.boq)-Math.abs(a.current-a.boq));
      const av = acctVal(a,acctSort.col), bv = acctVal(b,acctSort.col);
      const c = typeof av==="string" ? av.localeCompare(bv) : (av===bv ? 0 : av<bv ? -1 : 1);
      return acctSort.dir==="asc" ? c : -c;
    };
    const expandedRows = isExp ? scopedRows.filter(r=>r.csm===isExp).sort(acctCmp) : [];
    const acctCols = [["account","Account"],["eid","EID"],["boq","BOQ"],["m1","Month 1"],["m2","Month 2"],(expandedRows[0]&&expandedRows[0].s3)?["m3","Month 3"]:null,["current","Current"],["status","Status"],["basis","Basis"]].filter(Boolean);
    const toggleAcctSort = col => setAcctSort(cur => cur && cur.col===col ? (cur.dir==="desc" ? {col,dir:"asc"} : null) : {col, dir:(col==="account"||col==="eid")?"asc":"desc"});

    return (
      <div>
        {/* QTD vs Pacing retention */}
        <div style={{display:"grid",gridTemplateColumns:"1.3fr 1.3fr 1fr 1fr 1fr",gap:10,marginBottom:14}}>
          <div style={{background:"#141A3D",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"rgba(255,255,255,.6)",fontWeight:500,marginBottom:6}}>{domoAgg ? (domoAgg.open===1 ? "Month 1 retention (in progress)" : "Retention — Month "+domoAgg.month+" (confirmed)") : (monthOneOnly?"Month 1 billed so far":"QTD retention (confirmed)")}</div>
            <div style={{fontSize:30,fontWeight:600,color:"#fff",lineHeight:1}}>{fmtPct(qtdRet)}</div>
            <div style={{fontSize:13,color:"rgba(255,255,255,.55)",marginTop:6}}>{domoAgg ? (domoAgg.month===2 ? "Month 2 "+fmt$(domoAgg.rev)+" ÷ Month 1 "+fmt$(domoAgg.base)+" · Domo" : "Per Domo · "+fmt$(domoAgg.rev)+" billed of "+fmt$(domoAgg.boq)) : <>{fmt$(totalQtdConfirmed)} billed of {fmt$(totalBoq)}{monthOneOnly?" · Month 1 in progress":""}</>}</div>
          </div>
          <div style={{background:"#fff",border:"1.5px dashed #d97706",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#92400e",fontWeight:500,marginBottom:6}}>Pacing (full quarter)</div>
            <div style={{fontSize:30,fontWeight:600,color:"#d97706",lineHeight:1}}>{fmtPct(pacedRetShown)}</div>
            <div style={{fontSize:13,color:"#b45309",marginTop:6}}>assumes {pacingRows.length} unbilled accts continue</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Beginning</div>
            <div style={{fontSize:25,fontWeight:600,color:"#5378FC",lineHeight:1}}>{fmt$(totalBoq)}</div>
            <div style={{fontSize:13,color:"#808080",marginTop:6}}>{csmRows.length} CSMs</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Current (paced)</div>
            <div style={{fontSize:25,fontWeight:600,color:"#29355D",lineHeight:1}}>{fmt$(currentShown)}</div>
            <div style={{fontSize:13,color:"#808080",marginTop:6}}>{scopedRows.length} accounts</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Net (paced)</div>
            <div style={{fontSize:25,fontWeight:600,color:netShown>=0?"#16a34a":"#dc2626",lineHeight:1}}>{(netShown>=0?"+":"-")+fmt$(netShown)}</div>
          </div>
        </div>

        {/* Account coverage — Accounts Assigned always equals Active + Reactive exactly */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:10,marginBottom:14}}>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Accounts assigned</div>
            <div style={{fontSize:25,fontWeight:600,color:"#29355D",lineHeight:1}}>{scopedRows.length}</div>
            <div style={{fontSize:13,color:"#808080",marginTop:6}}>= active + reactive</div>
          </div>
          <div style={{background:"rgba(22,163,74,.06)",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#166534",fontWeight:500,marginBottom:6}}>Active</div>
            <div style={{fontSize:25,fontWeight:600,color:"#16a34a",lineHeight:1}}>{totalActive}</div>
            <div style={{fontSize:13,color:"#166534",marginTop:6}}>in cadence or open CER</div>
          </div>
          <div style={{background:"rgba(100,116,139,.08)",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#475569",fontWeight:500,marginBottom:6}}>Reactive</div>
            <div style={{fontSize:25,fontWeight:600,color:"#64748b",lineHeight:1}}>{totalReactive}</div>
            <div style={{fontSize:13,color:"#475569",marginTop:6}}>in neither</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>In cadence</div>
            <div style={{fontSize:25,fontWeight:600,color:"#0891b2",lineHeight:1}}>{totalCadenceAccts}</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:13,textTransform:"uppercase",color:"#808080",fontWeight:500,marginBottom:6}}>Open onboarding</div>
            <div style={{fontSize:25,fontWeight:600,color:"#d97706",lineHeight:1}}>{totalOnboardingAccts}</div>
          </div>
        </div>

        {/* Status breakdown */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:8,marginBottom:14}}>
          {[
            {l:"Added", desc:"New accounts — their first billed amount is added to the beginning-of-quarter total", rows:addedRows, col:"#6d28d9", bg:"rgba(124,58,237,.06)"},
            {l:"Increase", desc:"Existing accounts whose revenue grew this quarter", rows:increaseRows, col:"#166534", bg:"rgba(22,163,74,.06)", mv:"inc"},
            {l:"Decrease", desc:"Existing accounts whose revenue dropped this quarter", rows:decreaseRows, col:"#991b1b", bg:"rgba(220,38,38,.06)", mv:"dec"},
            {l:"Lost", desc:"Accounts that billed earlier in the quarter, then had no billing in a completed month", rows:lostRows, col:"#92400e", bg:"rgba(217,119,6,.06)", mv:"can"},
            {l:"No change", desc:"Accounts whose revenue held steady this quarter", rows:noChangeRows, col:"#5f5e5a", bg:"rgba(41,53,93,.05)"},
          ].map(t=>{
            const statusKey = t.l==="No change" ? "No Change" : t.l;
            const isActive = billingStatusFilter===statusKey;
            return (
            <div key={t.l} onClick={()=>setBillingStatusFilter(isActive?null:statusKey)}
              style={{background:t.bg,borderRadius:8,padding:"12px 14px",textAlign:"center",cursor:"pointer",
                border:isActive?"2px solid "+t.col:"2px solid transparent",transition:"border-color .15s"}}>
              {t.mv && mov.has
                ? <div style={{fontSize:24,fontWeight:600,color:t.col}}>{(mov[t.mv]>=0?"+":"-")+fmt$(mov[t.mv])}</div>
                : t.l!=="No change"
                  ? (t.l==="Added"
                      ? <div style={{fontSize:24,fontWeight:600,color:t.col}}>+{fmt$(t.rows.reduce((a,r)=>a+r.boq,0))}</div>
                      : <div style={{fontSize:24,fontWeight:600,color:t.col}}>{netOf(t.rows)>=0?"+":""}{fmt$(netOf(t.rows))}</div>)
                  : <div style={{fontSize:24,fontWeight:600,color:t.col}}>{t.rows.length}</div>}
              <div style={{fontSize:13,color:t.col}}>{t.l}{t.mv && mov.has ? <span style={{opacity:.7}}> · from Domo</span> : t.l!=="No change" && <span style={{opacity:.7}}> · {t.rows.length} accounts</span>}</div>
              <div style={{fontSize:13,color:t.col,opacity:.6,marginTop:4,lineHeight:1.3}}>{t.desc}</div>
              {t.mv && mov.has && (()=>{
                const key = t.mv; const sgn = key==="inc" ? 1 : -1;
                const tot = [0,1,2].map(i=>Object.values(mov.byCsm).reduce((s2,g2)=>s2+g2.m[i][key],0));
                return <div style={{fontSize:12,color:t.col,opacity:.75,marginTop:6,lineHeight:1.3}}>{tot.map((v,i)=>"M"+(i+1)+" "+(sgn>0?"+":"-")+fmt$(v)).join(" · ")}</div>;
              })()}
            </div>
            );
          })}
        </div>

        {mov.has && ["Increase","Decrease","Lost"].includes(billingStatusFilter) && (() => {
          const key = billingStatusFilter==="Increase" ? "inc" : billingStatusFilter==="Decrease" ? "dec" : "can";
          const rowsM = Object.entries(mov.byCsm).filter(([,g])=>Math.abs(g[key])>0.005).sort((a,b)=>Math.abs(b[1][key])-Math.abs(a[1][key]));
          const mk = (g,j) => { const x = g.m[j][key]; return x ? (key==="inc"?"+":"-")+fmt$(x) : "--"; };
          return (
            <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",marginBottom:14}}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{billingStatusFilter==="Lost"?"Cancel":billingStatusFilter} by CSM — Domo movement report ({rowsM.length})</div>
                <button onClick={()=>setBillingStatusFilter(null)} style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"}}>Clear ×</button>
              </div>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                  {["CSM","Month 1","Month 2","Month 3","Total"].map(h=>(
                    <th key={h} style={{padding:"8px 12px",textAlign:h==="CSM"?"left":"right",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {rowsM.length===0 && <tr><td colSpan={5} style={{padding:"10px 12px",color:"#808080"}}>None reported yet.</td></tr>}
                  {rowsM.map(([name,g])=>(
                    <tr key={name} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                      <td style={{padding:"6px 12px",color:"#29355D"}}>{dispName(name)}</td>
                      <td style={{padding:"6px 12px",textAlign:"right"}}>{mk(g,0)}</td>
                      <td style={{padding:"6px 12px",textAlign:"right"}}>{mk(g,1)}</td>
                      <td style={{padding:"6px 12px",textAlign:"right"}}>{mk(g,2)}</td>
                      <td style={{padding:"6px 12px",textAlign:"right",fontWeight:600}}>{(key==="inc"?"+":"-")+fmt$(g[key])}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          );
        })()}

        {billingStatusFilter && !(mov.has && ["Increase","Decrease","Lost"].includes(billingStatusFilter)) && (() => {
          const colMap = {CSM:"csm", Account:"account", EID:"eid", BOQ:"boq", Current:"current", Net:"net", Basis:"pacing"};
          const filteredAccts = scopedRows.filter(r=>r.status===billingStatusFilter).map(r=>({...r, net:r.current-r.boq}));
          filteredAccts.sort((a,b)=>{
            const av = a[billingStatusSort], bv = b[billingStatusSort];
            const cmp = typeof av==="string" ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase()) : av-bv;
            return billingStatusSortDir==="asc" ? cmp : -cmp;
          });
          const onSortClick = col => {
            if (billingStatusSort===col) setBillingStatusSortDir(d=>d==="asc"?"desc":"asc");
            else { setBillingStatusSort(col); setBillingStatusSortDir(col==="csm"||col==="account"||col==="eid"||col==="pacing" ? "asc" : "desc"); }
          };
          return (
            <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",marginBottom:14}}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{billingStatusFilter} accounts ({filteredAccts.length})</div>
                <button onClick={()=>setBillingStatusFilter(null)} style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"}}>Clear ×</button>
              </div>
              <div style={{overflowX:"auto",maxHeight:420,overflowY:"auto"}}>
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                  <thead>
                    <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                      {Object.entries(colMap).map(([h,col])=>(
                        <th key={h} onClick={()=>onSortClick(col)}
                          style={{padding:"8px 12px",textAlign:h==="CSM"||h==="Account"?"left":"right",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,position:"sticky",top:0,background:"#fff",cursor:"pointer",whiteSpace:"nowrap"}}>
                          {h} {billingStatusSort===col?(billingStatusSortDir==="asc"?"↑":"↓"):""}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredAccts.map((r,i)=>(
                      <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                        <td style={{padding:"6px 12px",color:"#29355D"}}>{dispName(r.csm)}</td>
                        <td style={{padding:"6px 12px",color:"#29355D"}}>{r.account}</td>
                        <td style={{padding:"6px 12px",textAlign:"right",fontFamily:"monospace",fontSize:11,color:"#808080"}}>{r.eid}</td>
                        <td style={{padding:"6px 12px",textAlign:"right",color:"#5378FC"}}>{fmt$(r.boq)}</td>
                        <td style={{padding:"6px 12px",textAlign:"right",fontWeight:500}}>
                          {fmt$(r.current)}
                          {r.pacing && <i className="ti ti-clock" style={{fontSize:11,color:"#d97706",marginLeft:5}} title={"Carried forward from "+r.lastConfirmed}/>}
                        </td>
                        <td style={{padding:"6px 12px",textAlign:"right",fontWeight:600,color:r.net>=0?"#16a34a":"#dc2626"}}>{r.net>=0?"+":""}{fmt$(r.net)}</td>
                        <td style={{padding:"6px 12px",textAlign:"right",fontSize:11,color:r.pacing?"#d97706":"#808080"}}>{r.pacing?"Pacing":"Confirmed"}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          );
        })()}

        {/* Per-CSM table */}
        <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",marginBottom:14}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.1)"}}>
                {thSortB("name","CSM","left")}
                {thSortB("activeAccts","Active")}
                {thSortB("reactiveAccts","Reactive")}
                {thSortB("accts","Total Accounts Assigned")}
                {thSortB("boq","BOQ")}
                {thSortB("qtdCurrent","QTD Current")}
                {thSortB("qtdRet","QTD Retention")}
                {thSortB("current","Paced Current")}
                {thSortB("pacedRet","Paced Retention")}
                {thSortB("movInc","Increase")}
                {thSortB("movDec","Decrease")}
                {thSortB("movCan","Cancel")}
                {thSortB("pacingCount","Pacing Accts")}
              </tr>
            </thead>
            <tbody>
              {sortedCsmRows.map(g=>(
                <React.Fragment key={g.name}>
                  <tr onClick={()=>setBillingExpanded(isExp===g.name?null:g.name)} style={{cursor:"pointer",borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                    <td style={{padding:"10px",fontWeight:600,color:"#29355D"}}>{isExp===g.name?"▾ ":"▸ "}{dispName(g.name)}</td>
                    <td style={{padding:"10px",textAlign:"right",color:"#16a34a",fontWeight:500}}>{g.activeAccts}</td>
                    <td style={{padding:"10px",textAlign:"right",color:"#64748b",fontWeight:500}}>{g.reactiveAccts}</td>
                    <td style={{padding:"10px",textAlign:"right"}}>{g.accts}</td>
                    <td style={{padding:"10px",textAlign:"right",color:"#5378FC"}}>{fmt$(g.boq)}</td>
                    <td style={{padding:"10px",textAlign:"right"}}>{fmt$(g.qtdCurrent)}</td>
                    <td style={{padding:"10px",textAlign:"right",fontWeight:600,color:retCol(g.qtdRet)}}>{fmtPct(g.qtdRet)}</td>
                    <td style={{padding:"10px",textAlign:"right",fontWeight:600}}>{fmt$(g.current)}</td>
                    <td style={{padding:"10px",textAlign:"right",fontWeight:600,color:retCol(g.pacedRet)}}>{fmtPct(g.pacedRet)}</td>
                    <td style={{padding:"10px",textAlign:"right",color:g.movInc?"#166534":"#aaa"}}>{g.movInc?"+"+fmt$(g.movInc):"--"}</td>
                    <td style={{padding:"10px",textAlign:"right",color:g.movDec?"#991b1b":"#aaa"}}>{g.movDec?"-"+fmt$(g.movDec):"--"}</td>
                    <td style={{padding:"10px",textAlign:"right",color:g.movCan?"#92400e":"#aaa"}}>{g.movCan?"-"+fmt$(g.movCan):"--"}</td>
                    <td style={{padding:"10px",textAlign:"right",color:g.pacingCount>0?"#d97706":"#aaa"}}>{g.pacingCount}</td>
                  </tr>
                  {isExp===g.name && (
                    <tr style={{background:"rgba(41,53,93,.02)"}}>
                      <td colSpan={13} style={{padding:0}}>
                         {(() => {
                           // How the account rows below compare with Domo's movement for this CSM.
                           const g = sortedCsmRows.find(x=>x.name===isExp);
                           const by = st => expandedRows.filter(r=>r.status===st);
                           const amt = st => by(st).reduce((t,r)=>t+(r.current-r.boq),0);
                           const lost = by("Lost"), dec = by("Decrease"), inc = by("Increase").concat(by("Added"));
                           const sg = n => (n>=0?"+":"-")+fmt$(n);
                           return (
                             <div style={{padding:"8px 44px",fontSize:12,color:"#29355D",background:"rgba(41,53,93,.03)",lineHeight:1.6}}>
                               <b>Account rows:</b> Lost {lost.length} ({sg(amt("Lost"))}) · Decrease {dec.length} ({sg(amt("Decrease"))}) · Increase {inc.length} ({sg(inc.reduce((t,r)=>t+(r.current-r.boq),0))})
                               {g && mov.has && mov.byCsm[g.name] && <> &nbsp;|&nbsp; <b>Domo:</b> Cancel {g.movCan?sg(g.movCan):"$0"}{(()=>{const m=mov.byCsm[g.name].m; return m.some(x=>x.can) ? " ("+m.map((x,i)=>"M"+(i+1)+" -"+fmt$(x.can)).join(", ")+")" : "";})()} · Decrease {g.movDec?sg(g.movDec):"$0"} · Increase {g.movInc?sg(g.movInc):"$0"}</>}
                               <span style={{color:"#808080"}}> — Lost = no billing in a completed month; accounts that haven't billed yet this month are carried at their last billed amount.</span>
                             </div>
                           );
                         })()}
<table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                          <thead>
                            <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                              {acctCols.map(([col,h])=>{
                                const on = acctSort && acctSort.col===col;
                                return (
                                  <th key={col} onClick={()=>toggleAcctSort(col)} title="Click to sort"
                                    style={{padding:col==="account"?"6px 12px 6px 44px":"6px 12px",textAlign:col==="account"?"left":"right",fontSize:11,textTransform:"uppercase",color:on?"#FF5000":"#808080",fontWeight:500,cursor:"pointer",userSelect:"none",whiteSpace:"nowrap"}}>
                                    {h}{on ? (acctSort.dir==="desc"?" ▼":" ▲") : <span style={{color:"#ccc",fontSize:9}}> ↕</span>}
                                  </th>
                                );
                              })}
                            </tr>
                          </thead>
                          <tbody>
                            {expandedRows.map((r,i)=>(
                              <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                                <td style={{padding:"6px 12px 6px 44px",color:"#29355D"}}>{r.account}</td>
                                <td style={{padding:"6px 12px",textAlign:"right",fontFamily:"monospace",fontSize:11,color:"#808080"}}>{r.eid}</td>
                                <td style={{padding:"6px 12px",textAlign:"right",color:"#5378FC"}}>{fmt$(r.boq)}</td>
                                 <td style={{padding:"6px 12px",textAlign:"right",color:r.m1==null?"#aaa":"#29355D"}}>{r.m1==null?"—":fmt$(r.m1)}</td>
                                 <td style={{padding:"6px 12px",textAlign:"right",color:r.m2==null?"#aaa":"#29355D"}}>{r.m2==null?"—":fmt$(r.m2)}</td>
                                 {r.s3 && <td style={{padding:"6px 12px",textAlign:"right",color:r.m3==null?"#aaa":"#29355D"}}>{r.m3==null?"—":fmt$(r.m3)}</td>}
                                <td style={{padding:"6px 12px",textAlign:"right",fontWeight:500}}>
                                  {fmt$(r.current)}
                                  {r.pacing && <i className="ti ti-clock" style={{fontSize:11,color:"#d97706",marginLeft:5}} title={"Carried forward from "+r.lastConfirmed}/>}
                                </td>
                                <td style={{padding:"6px 12px",textAlign:"right",fontWeight:r.status==="No Change"?400:600,color:r.status==="Lost"?"#92400e":r.status==="Decrease"?"#991b1b":(r.status==="Increase"||r.status==="Added")?"#166534":"#808080"}}>{r.status}</td>
                                <td style={{padding:"6px 12px",textAlign:"right",fontSize:11,color:r.pacing?"#d97706":"#808080"}}>{r.pacing?"Pacing":"Confirmed"}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

    const visibleAlerts = (churnAlerts||[]).filter(a => {
    if (managerCoaches) { const i=lk(a.csm); if(!(i&&managerCoaches.includes(i.c))) return false; }
    if (filterCoach) { const i=lk(a.csm); if(!(i&&i.c===filterCoach)) return false; }
    if (filterCSM && a.csm!==filterCSM) return false;
    return true;
  });
  const todayStr = new Date().toISOString().slice(0,10);
  const yesterStr = new Date(Date.now()-86400000).toISOString().slice(0,10);
  const recentAlerts = visibleAlerts.filter(a => a.date===todayStr||a.date===yesterStr);

  return (
    <div>
      {recentAlerts.length>0&&<div style={{background:"rgba(220,38,38,.05)",border:"1px solid rgba(220,38,38,.25)",borderRadius:12,padding:16,marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:10}}>
          <span style={{fontSize:16,fontWeight:600,color:"#dc2626"}}>🔴 New Churn Detected</span>
          <span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:"rgba(220,38,38,.12)",color:"#991b1b"}}>{recentAlerts.length} account{recentAlerts.length!==1?"s":""} · {recentAlerts[0].date}</span>
          <span style={{fontSize:13,color:"#808080",marginLeft:"auto",fontStyle:"italic"}}>Click a CSM to see detail</span>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8}}>
          {recentAlerts.map((a,i)=>{
            const col=a.type==="MC"?"#dc2626":"#7f1d1d";
            return <div key={i} onClick={()=>onSelectCSM&&onSelectCSM(a.csm)}
              style={{background:"#fff",border:"0.5px solid rgba(220,38,38,.2)",borderLeft:"3px solid "+col,borderRadius:8,padding:"8px 12px",cursor:"pointer"}}
              onMouseEnter={e=>e.currentTarget.style.background="#FFF5F5"}
              onMouseLeave={e=>e.currentTarget.style.background="#fff"}>
              <div style={{marginBottom:3}}><span style={{fontSize:12,fontWeight:600,padding:"1px 7px",borderRadius:20,background:a.type==="MC"?"rgba(220,38,38,.1)":"rgba(127,29,29,.1)",color:col}}>{a.type} Churn</span></div>
              <div style={{fontSize:12,fontWeight:500,color:"#29355D",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{a.account}</div>
              <div style={{fontSize:13,color:"#808080",marginTop:2}}>{a.csm}</div>
            </div>;
          })}
        </div>
      </div>}

      {/* Churned accounts full list modal — shared across all Book of Business sub-tabs */}
      {churnModal&&<div onClick={()=>setChurnModal(false)}
        style={{position:"fixed",inset:0,background:"rgba(0,0,0,.45)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:20}}>
        <div onClick={e=>e.stopPropagation()}
          style={{background:"#fff",borderRadius:14,width:"100%",maxWidth:820,maxHeight:"85vh",display:"flex",flexDirection:"column",boxShadow:"0 8px 40px rgba(0,0,0,.18)"}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"18px 24px",borderBottom:"0.5px solid rgba(41,53,93,.1)"}}>
            <div>
              <div style={{fontSize:16,fontWeight:700,color:"#29355D"}}>All Churned Accounts</div>
              <div style={{fontSize:12,color:"#808080",marginTop:2}}>{allChurnedRows.length} accounts · {churnCSMs.length} CSMs</div>
            </div>
            <div style={{display:"flex",gap:8,alignItems:"center"}}>
              <button onClick={exportChurnCSV}
                style={{padding:"7px 16px",borderRadius:8,border:"none",background:"#29355D",color:"#fff",fontSize:12,fontWeight:600,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}>
                ⬇ Export CSV
              </button>
              <button onClick={()=>setChurnModal(false)}
                style={{padding:"7px 12px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:13,cursor:"pointer"}}>✕</button>
            </div>
          </div>
          <div style={{overflowY:"auto",flex:1,padding:"0 24px 16px"}}>
            <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,marginTop:12}}>
              <thead style={{position:"sticky",top:0,background:"#fff",zIndex:1}}>
                <tr>
                  {["CSM","Coach","Account","Enterprise ID","Products"].map(h=>(
                    <th key={h} style={{padding:"8px 8px 8px 0",borderBottom:"1.5px solid rgba(41,53,93,.1)",textAlign:"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:600,whiteSpace:"nowrap"}}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {allChurnedRows.map((r,i)=>(
                  <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.05)"}}>
                    <td style={{padding:"8px 8px 8px 0",fontWeight:500,color:"#29355D",whiteSpace:"nowrap"}}>{r.csm}</td>
                    <td style={{padding:"8px 8px 8px 0",color:"#808080",whiteSpace:"nowrap"}}>{r.coach}</td>
                    <td style={{padding:"8px 8px 8px 0",maxWidth:220,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{r.account}</td>
                    <td style={{padding:"8px 8px 8px 0",fontFamily:"monospace",color:"#808080",fontSize:13,whiteSpace:"nowrap"}}>{r.eid}</td>
                    <td style={{padding:"8px 8px 8px 0"}}>
                      <div style={{display:"flex",flexWrap:"wrap",gap:3}}>
                        {r.products.map((p,j)=>(
                          <span key={j} style={{fontSize:12,padding:"1px 7px",borderRadius:20,background:"rgba(220,38,38,.08)",color:"#991b1b",fontWeight:500,whiteSpace:"nowrap"}}>{p}</span>
                        ))}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>}

      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16}}>
        <div style={{display:"flex",gap:2,background:"#ECEEF1",borderRadius:8,padding:3}}>
          {[["overview","Q2 Final BoB"],["q3final","✅ Q3 Final BoB"],["billing","📊 Current Quarter BoB (Billing)"],["monthly","📅 Current Quarter Monthly Breakout"]].filter(([t])=>!hiddenBobTab(t)).map(([t,l])=>(
            <button key={t} onClick={()=>setBobTab(t)}
              style={{padding:"5px 14px",fontSize:12,fontWeight:500,border:"none",borderRadius:6,cursor:"pointer",
                background:activeBobTab===t?"#fff":"transparent",color:activeBobTab===t?"#29355D":"#808080",
                boxShadow:activeBobTab===t?"0 1px 3px rgba(0,0,0,.08)":"none"}}>
              {l}
            </button>
          ))}
        </div>
      </div>
      {activeBobTab==="overview"   && renderQ2DomoBoB()}
      {activeBobTab==="sfpreview"  && renderSFPreview()}
      {activeBobTab==="billing"    && renderBillingBoB()}
      {activeBobTab==="monthly"    && renderMonthlyBreakout()}
      {activeBobTab==="q3final"    && renderQ3Final()}
    </div>
  );
}

// ── PIN LOCK ───────────────────────────────────────────────────────────────
const USER_CREDS = {
  "6d43c88d47f13011d1a5265f0007c2e1403c9d98e23b51b35bffa00a6d5177ea": {"name": "Jake Baldwin", "role": "manager"},
  "daab3aa68185b677bd3c8d63f12e48eacb0851d98d635137e531fd579a452486": {"name": "Carrie Reece", "role": "manager"},
  "da5d26410ae112bfd2513b4d4eb0497ccf8eeb095cd613fee834e521705d8f20": {"name": "Aaron Taylor", "role": "coach"},
  "9d95bba7023609ee9e3da95b119f27d8f0a7c2412c1c773010f6bd5b8cea0d94": {"name": "Kendra Morelli", "role": "coach"},
  "689e02bf0aac5af7db656b4af619d2c212def8a3a28cd1254ed62627a4abc095": {"name": "Mia O\u2019Dirling", "role": "coach"},
  "1fdc5156dff53e1ed8febfd0bfdfeedba271cde3e7bae67acd44e715a1badc78": {"name": "Chase Boyd", "role": "coach"},
  "d8c4d37261d7aaa4bbafe4ccfe334e09fbe181c84de22e9a561dfe02b0958aa0": {"name": "Elizabeth White", "role": "coach"},
  "cc28d893176b8cd8875730d1fe25151723d643debede6e093f742befdcf1ff0f": {"name": "Trisha Stalnaker", "role": "coach"},
  "3ee51d04715939ef0e492f7b87bf1dcaf2c0b4a16b753f19d7a92e96ba01b8db": {"name": "Newell Godwin", "role": "coach"},
  "4d4c1c36c59db173403ddd916cc299447ed999ed5612f6ff3009b33f09b6954b": {"name": "Adam Murphy", "role": "csm"},
  "2fe8980f829f6bc345a8b467a01c39cbfcbc605126f9208894660e6b9aad9cca": {"name": "Tyler Grant", "role": "csm"},
  "43116f46b986a4b52e32a95960280f6fc79f702526fa598a5eaef6541c108943": {"name": "Marco Tovar", "role": "csm"},
  "027ffe049491405f2a035703bea6c2d4e66e8f72a5c117e31092fbe786f3216a": {"name": "Alvin Cole", "role": "csm"},
  "7bbecb0907b148d0a9c25733f0d276ac0cc9e60664aa1bdb77bc8d33ad6c8557": {"name": "Matthew Reedy", "role": "csm"},
  "7dbc9e01698ff64493e4d1f7f993a8999a00617345a955bf1beec9e0f84229d4": {"name": "Jennifer Koly", "role": "csm"},
  "3eaabc8ccc9d875bee02a0123e09a1fbce8b172c862a924f01dc8fa83b198645": {"name": "Kim Mcdonald", "role": "csm"},
  "a34c7305af5b1b2cea20ff1591696acf02402faf4f4f38400ab36c421b11fe81": {"name": "Jake Tayler", "role": "csm"},
  "620e9c1f98e4730c1968dd7e14627cdff6689e377fa8ff7d5be4fd3540b57543": {"name": "Benjamin Sypher", "role": "csm"},
  "d44f637a200880a3dd20cf617485f6b383de1f02b98ee96df2bf0e70c22e8291": {"name": "Ironelis Cabrera Bautista", "role": "csm"},
  "f1268e501bb8fe4e89f65acf4a2cd16d77c512c00ee381f8278b3a8e9248df8a": {"name": "Juan Sanchez", "role": "csm"},
  "56fee0650f471b6a677901e473aaa4ef06b93198f3dae85a15c5fc260572266d": {"name": "Lisbeth Gruning Soriano", "role": "csm"},
  "d7ccad3f6bbcb9a9eeb3a0fee0351140eb800f410b2fcb2a3c27e55f3d85efb8": {"name": "Jaelene Alejo Rodriguez", "role": "csm"},
  "df710e1f7dd04d8c460fe94df7ed35be7da7383452c05a243d13509b9aa74172": {"name": "Alejandro Rodriguez-Medina", "role": "csm"},
  "5f0e92362198dc68190b3e7ba044e6475ae036de70be6536a056de57290d3a03": {"name": "Anthony Yen", "role": "csm"},
  "bdcc8eeedf70ba85a663d687e2c016ce09d1e5e221191d274bfd73eba44af5b2": {"name": "Ashley Shaffer", "role": "csm"},
  "01b347421433eccdad2e9f6885386c67057d51c6741f4aec5465010301e70791": {"name": "Ashley Vasquez Mena", "role": "csm"},
  "0354fa127deb6e3b93672221f6ff949087c73ca67a45bc88ddcbde6042d40a8a": {"name": "Chelsea Dingus", "role": "csm"},
  "cb850da6bf12d5c41fb11797bc8d3386b9b82014cf1f7eeaf65eaf917ba2f0db": {"name": "Damita Hill", "role": "csm"},
  "06ec44ccee3b23b9e067e96afb796d3b8d75ac7701185f649c61e405c282bdf8": {"name": "Darling Danais Santos Taveras", "role": "csm"},
  "d5c4f67a138cbcbcf840e8f78ce5280fc4f07beaf61c725ef109c8da727c3fd4": {"name": "Deivis Pena", "role": "csm"},
  "152bf02d1a3d3094d00cbce4933d5e38a402fa94ebad8c225e03fd98a3483441": {"name": "Dorka Frias Lantigua", "role": "csm"},
  "d16c1a995ccb00486f11d8c98fbbd6431012a553714fa0d55a62f5304c285878": {"name": "Elianny Tena Antigua", "role": "csm"},
  "c6b4c26e25da2dadec4164bd0a517057cfd5a1e873700a843ab37f4ef270d8ec": {"name": "Eric Johnson", "role": "csm"},
  "0b6632be5e33ac5bdbe9659a328959a19b42ce095057e04703c9c05c2ee139d2": {"name": "Felix Caba Jimenez", "role": "csm"},
  "aa71543206a78cb135b205658666838a3e83f16cd1c2b5b53372e656aedb22ea": {"name": "Florence Francois Nova", "role": "csm"},
  "cc2632d8e992a947a9b8af5be997cc4de0c4914067fe49e754435993606835f9": {"name": "Heidi Torres Uribe", "role": "csm"},
  "041669688dba6edca905acae363296e29902c37b43adcceb7113eb81e1ddb1a1": {"name": "Irina Larianni Molina Molina", "role": "csm"},
  "485d997d70d9483c517eb6f36b649bf37d701e15b0f398df6d01b478d164e82c": {"name": "Jathzelyn Elizabeth Fortuna Paulino", "role": "csm"},
  "7a81ab9d68095dc360c48b36423e5bd332a71385a1dec061bbbb6f2f3e3999a3": {"name": "Johnny Cornielle", "role": "csm"},
  "b99427238b182d603134bd9c45d0c7a2611e1ff58b9f37f91b613f0bac0949ef": {"name": "Joseph Guillermo Carmona Garcia", "role": "csm"},
  "48f599a9094eb9a4fcd2ff73dd158208d3a2e0d8769a32e3c3795fc8791a0a71": {"name": "Juan Liberato", "role": "csm"},
  "59712c920a3cc7ca6887718c0dc5124b1f3e47b57d04e9e0ec9186e6d0a62f6b": {"name": "Karen Capellan Tavarez", "role": "csm"},
  "c170ab55d53bb6560d7ba4b0ffa5bfb2ab2acab55906110b7d6ed444f80dc8da": {"name": "Karissa Hernandez", "role": "csm"},
  "a2541e84e912f4f5dd32ce131abdb6b1fdc9cf315790f10c90e299cab67daa47": {"name": "Karmita Turner", "role": "csm"},
  "60d523c99e38a30e4b889688cf2563ae6b745aa77b41c3d5b7a7fa9606aaa4cf": {"name": "Katelyn Ankrom", "role": "csm"},
  "d413a4731e3205dfd986119470725037a7454091a77868ed3b17dff737290929": {"name": "Kellie Lester", "role": "csm"},
  "69769ab78b2e30ed39fa27bb7f273a074ebebb9e2ab82b2f9c00f36f3abdb851": {"name": "Kennedy Sanchez", "role": "csm"},
  "3ca74779bdf0f0ba587f6a5dd2714505248a84002b1aeda3e63646fe0ed4b4fe": {"name": "Kyle Dye", "role": "csm"},
  "bcaf29cf76c157164339236eb7b4a3038d4e0bd039eaa1f5919ab2efb1a23239": {"name": "Libby Booher", "role": "csm"},
  "aced70051e58a8841d88279bded07894af517957690986ff6ceff4f11870ae3d": {"name": "Luis Aguasvivas Peralta", "role": "csm"},
  "d0ea28283d465708b25553535043283e801e26da23030320d6b649f2b3e4e8c6": {"name": "Mark Velazquez", "role": "csm"},
  "7b4f6f46093c9812bff7745ec3bc0f70d49ad40f18ae3bba91f719f15c0571f7": {"name": "Merve (MJ) Brielmann", "role": "csm"},
  "187e96763937a4e2c3461ae642b88a030f513fb3e9cd7e44d99144cd23328f4b": {"name": "Michael Furlong", "role": "csm"},
  "33c62a2a336ae37ca20ef215f25803de63d9df76a391a35efece4ad27959324e": {"name": "Misti Dixon", "role": "csm"},
  "67a6e8768bea569a406f2c4689c0dd62926e01dfe00dcc240c111165ae98e749": {"name": "Misty Decatur", "role": "csm"},
  "80dd61da7ce1edccaa43d2d60207c482e397bdd7f7efe7ad2a222d35dde2bc8c": {"name": "Rafael Sencion Sencion", "role": "csm"},
  "453fc8e8ed928121e245f03a32ba8981101989ee74dae86822144a3e4aecc508": {"name": "Saira Julian Guzman", "role": "csm"},
  "dcce7a9a1b433712b2bf9f5277947bbff7f4ac92b9007df413687b2c191cadd0": {"name": "Samuel Frias De Paula", "role": "csm"},
  "53e38ea20dcd0179a28f542304fceea1e2e36d00a8b31bb2dd7b0af44bd5765e": {"name": "Sarah Swanson", "role": "csm"},
  "ce0def455fe638a6c621de7f42b868e0af232f71d1664d691f89a63bcddc543d": {"name": "Sati Ananda Pimentel Malespin", "role": "csm"},
  "7b4261f5afa3de11408ed91980e35e585292e46cc265cd41dad35487f815c93d": {"name": "Scott Mather", "role": "csm"},
  "a39ff608d7c5bc24e03340701adfa5728b72b6b9933f56ffb477ec888ac5c0d6": {"name": "Stacy Roers", "role": "csm"},
  "e2688cb007b9ecd1db04c6345f854a594df036a8fd08c15cb058476a989615b4": {"name": "Steven Saunders", "role": "csm"},
  "6656cb1339533eeca99806086421e15deb9e38a25e40c5d2d62e822e4ae46997": {"name": "Taylor Kidd", "role": "csm"},
  "c5e109e0af901779a8dc7f0ceca77c2fae7fca22a3a96ad5e794a8f1707d30d6": {"name": "Victor Abner Moscoso Fernandez", "role": "csm"},
  "663f73f8af157c158248e72eb2d6548f7219b4231609b732ccc6484522628c6d": {"name": "Wilson Mercedes", "role": "csm"},
  "4fdc8d7d404bc07349ffce4cd89e1086a602d2d0333732a7b0c917314035492d": {"name": "Yessica Montero Urena", "role": "csm"},
  "b4170c25efd27ef305728ccb5276772a9ad321e43fa9fa03cb78e3a662a9aa43": {"name": "Yolanda Ramirez", "role": "csm"},
  "04e97796ac4d1ffe851398d3a25afad5f62916ef5ac22f6f10e83192dc15e8c3": {"name": "Dave Crisler", "role": "csm"},
  "cead18006a4de84ec2152071abe3deaf2bb386a00070f29f69c6e534c3d386f0": {"name": "Ellise Payne", "role": "csm"},
  "395e09e946b0043f8b3cc0758674aa20bf89234dd07e26b5b6351be7a861f759": {"name": "Indu Vijay", "role": "csm"},
  "3c06bc19eae1dddc102fdcc0ad552882adbf437ca3645f24b019ffec4328471b": {"name": "Matt Daly", "role": "csm"},
  "c08ee2a296e9cc80f185cf84596b17f6dc4e29df05c403f2b0fb077876289cb8": {"name": "Nikita Siepen-Bowers", "role": "csm"},
  "5bca1fc5f27e6d49017d2084b4f760431616e8b37f53134b9020c2add3b316a7": {"name": "Peter Manalac", "role": "csm"},
  "497e671df1de83a45eec09ac98062e8149b2f4cc8ca4e9cfbf89dc86a45404dd": {"name": "Sakshi Mahalwal", "role": "csm"},
  "a04f132c7c93df8b0d896a5334fd89ad933ea7747ff70cbb940722e9359a2235": {"name": "Sylvia Appla", "role": "csm"},
  "5313e5bf17148de844ff74be3663d47c6e361ca469b30a36337701233c89a15e": {"name": "Tracy-Ann Gaudencio", "role": "csm"},
  "f7a13fbd11a5bebce6bfcd0b1666545ff83d11bc39eb2e39c5a19775508af495": {"name": "Warda Gul", "role": "csm"},
  "604bdba4ae56af689c9c920d4b367e3c8935d567050efc6975cdbc098830af06": {"name": "Zoltan Rudolf", "role": "csm"},
  // Ara Dutt's team (Dec 2026)
  "bfbbc7d8940c314e3b46b2432b59ac4db3fcab21945730f72869e28d8759e286": {"name": "Ara Dutt", "role": "coach"},
  "ed9253c2fe833192c6aa6ef3067a8d1bd829f7e9b0e34c49c04a9b0a2e28687c": {"name": "Daniel Bhatt", "role": "csm"},
  "c564c8d54a00a9eb71216838d498cfc86d4e06018608d91c1035e1689d100e2a": {"name": "Giselle Sharma", "role": "csm"},
  "bf6d6530622f4e697ed1e27a50a85090cfb952eeaaa619c979836f659c46720e": {"name": "Mona Minz", "role": "csm"},
  "298435ff505cb8c31f9c5eb0adb5893b8c7c8aa61e1cfddf873326fe24b221be": {"name": "Jack Kalra", "role": "csm"},
  "0c77ed341492be1ab826c8e20d9ac3969dd8cfc81167531efac5412075800ad0": {"name": "Rachael Sahni", "role": "csm"},
  "2cdf8ea6075c80ecb3bde9d55433e51e2d4b524ea97d03d89bcc30e76c830771": {"name": "Brandon Rayneau", "role": "csm"},
  "2334b98bcb4ab2c5c9719b5c2d11d91304e6cac85e923dd88c1b603a18c0160b": {"name": "Annie Daniel", "role": "csm"},
  "df9b3513da9664872bcf3bb785ac9ebb7edf43fb6c0d3b0759c4783034ccd682": {"name": "Derek Zadoo", "role": "coach"},
};

function sha256(str) {
  // Simple synchronous SHA-256 using SubtleCrypto — returns a promise
  return crypto.subtle.digest("SHA-256", new TextEncoder().encode(str))
    .then(buf => Array.from(new Uint8Array(buf)).map(b=>b.toString(16).padStart(2,"0")).join(""));
}

function PinLock({onUnlock}) {
  const [val,setVal]=useState("");
  const [err,setErr]=useState(false);
  const [checking,setChecking]=useState(false);

  const check = async () => {
    if (!val.trim()) return;
    setChecking(true);
    try {
      const h = await sha256(val.trim());

      // Master PIN check (existing hash)
      if (val.trim() === PIN) {
        onUnlock({role:"master", name:""});
        return;
      }

      // Per-user PIN check
      const user = USER_CREDS[h];
      if (user) {
        onUnlock(user);
        return;
      }

      setErr(true); setVal(""); setTimeout(()=>setErr(false),1500);
    } finally { setChecking(false); }
  };

  return (
    <div style={{minHeight:"100vh",background:"#F4F6FB",display:"flex",alignItems:"center",justifyContent:"center"}}>
      <div style={{background:"#fff",borderRadius:16,padding:"40px 36px",boxShadow:"0 4px 32px rgba(41,53,93,.12)",textAlign:"center",width:340}}>
        <div style={{width:56,height:56,borderRadius:"50%",background:"#29355D",display:"flex",alignItems:"center",justifyContent:"center",margin:"0 auto 20px",fontSize:24}}>🔒</div>
        <div style={{fontFamily:"Nunito,sans-serif",fontSize:20,fontWeight:800,color:"#29355D",marginBottom:6}}>CSM Coaching Dashboard</div>
        <div style={{fontSize:13,color:"#808080",marginBottom:24}}>Enter your PIN to continue</div>
        <input type="password" value={val} onChange={e=>setVal(e.target.value)} onKeyDown={e=>e.key==="Enter"&&check()}
          placeholder="Enter PIN" autoFocus
          style={{width:"100%",padding:"10px 14px",fontSize:15,borderRadius:10,border:"1px solid "+(err?"#dc2626":"rgba(41,53,93,.2)"),outline:"none",textAlign:"center",letterSpacing:4,marginBottom:12,fontFamily:"inherit"}}/>
        {err&&<div style={{color:"#dc2626",fontSize:12,marginBottom:10}}>Incorrect PIN — check with your coach</div>}
        <button onClick={check} disabled={checking}
          style={{width:"100%",padding:11,background:"#FF5000",border:"none",borderRadius:10,color:"#fff",fontSize:14,fontWeight:700,cursor:"pointer",fontFamily:"inherit",opacity:checking?0.7:1}}>
          {checking?"Checking...":"Sign In"}
        </button>
        <div style={{fontSize:13,color:"#808080",marginTop:16}}>Contact your coach if you need your PIN</div>
      </div>
    </div>
  );
}

// ── MAIN APP ───────────────────────────────────────────────────────────────

// ═══════════════════════════════════════════════════════════════════════════
// MY DASHBOARD — self-contained. To revert: remove this block + 3 lines below.
// ═══════════════════════════════════════════════════════════════════════════
// ── "Did I win yesterday?" ────────────────────────────────────────────────
// Click-to-reveal, matching the fun/gamified spirit of the original ask.
// Individual view for a single CSM (win/loss + streak), team grid for a
// coach/master scope (per-CSM badges + an aggregate "X of Y won" header).
// A win requires BOTH: every cadence touchpoint due yesterday completed,
// AND zero currently-urgent Fulfillment Items. FI urgency is a live state
// check (Unengaged, past-threshold aging, etc.), not a dated daily event
// like cadence — there's no historical FI snapshot to know when something
// became urgent on a specific day. So it factors into today's win/loss,
// but the streak stays cadence-only; a stuck FI would otherwise make the
// streak concept meaningless (blocked indefinitely by one hard case).
function DidIWinYesterday({csms=[], cadenceFull=[], fiRows=[]}) {
  const [revealed, setRevealed] = React.useState(false);
  const dailyMap = React.useMemo(() => buildCadenceDailyMap(cadenceFull), [cadenceFull]);
  const yesterdayKey = dayKeyOffset(1);

  const getMyUrgentFIs = name => {
    const csmNorm = norm(name) || name;
    return (fiRows||[]).filter(r => {
      if (typeof fiIsUrgent !== "function" || !fiIsUrgent(r)) return false;
      const fiN = norm(r.fiOwner)||r.fiOwner, ofN = norm(r.ofOwner)||r.ofOwner;
      return fiN===csmNorm || ofN===csmNorm;
    });
  };

  const results = csms.map(c => {
    const y = getCadenceDayResult(c.name, dailyMap, yesterdayKey);
    const urgentFIs = getMyUrgentFIs(c.name);
    return {
      name: c.name, ...y, streak: getCadenceStreak(c.name, dailyMap),
      urgentFIs,
      // Overall win needs BOTH clean cadence AND zero urgent FIs. If nothing
      // was due yesterday, hasData stays about cadence specifically, but the
      // FI check still gates the overall win either way.
      win: y.win && urgentFIs.length===0,
    };
  });
  const isTeam = results.length > 1;
  const withData = results.filter(r=>r.hasData || r.urgentFIs.length>0);
  const winCount = results.filter(r=>r.win).length;

  const card = {background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:16,textAlign:"center"};
  const resetBtn = {marginTop:14,padding:"6px 16px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"};

  if (!revealed) return (
    <div style={card}>
      <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:4}}>🏆 Did {isTeam?"your team":"you"} win yesterday?</div>
      <div style={{fontSize:12,color:"#808080",marginBottom:14}}>Every cadence touchpoint due yesterday, plus any urgent Fulfillment Items, checked</div>
      <button onClick={()=>setRevealed(true)}
        style={{padding:"10px 28px",borderRadius:20,border:"none",background:"#FF5000",color:"#fff",fontSize:14,fontWeight:700,cursor:"pointer"}}>
        Find out →
      </button>
    </div>
  );

  if (isTeam) return (
    <div style={card}>
      <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:2}}>
        {csms.length===0 ? "Nothing to check" : winCount+" of "+csms.length+" CSM"+(csms.length===1?"":"s")+" won yesterday"}
      </div>
      <div style={{fontSize:12,color:"#808080",marginBottom:14}}>Zero cadence misses, zero urgent Fulfillment Items</div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(160px,1fr))",gap:8,textAlign:"left"}}>
        {results.map(r=>{
          const col = r.win ? "#16a34a" : "#dc2626";
          const bg  = r.win ? "rgba(22,163,74,.06)" : "rgba(220,38,38,.06)";
          const cadIssues = r.hasData && !r.win ? r.items.length : 0;
          const fiIssues = r.urgentFIs.length;
          return (
            <div key={r.name} style={{background:bg,borderRadius:8,padding:"8px 12px",borderLeft:"3px solid "+col}}>
              <div style={{fontSize:12,fontWeight:600,color:"#29355D",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(r.name)}</div>
              <div style={{fontSize:12,color:col,fontWeight:500}}>
                {r.win ? "Won"+(r.streak>1?" · "+r.streak+" day streak":"")
                  : [cadIssues>0 && cadIssues+" cadence", fiIssues>0 && fiIssues+" FI"].filter(Boolean).join(" · ")}
              </div>
            </div>
          );
        })}
      </div>
      <button onClick={()=>setRevealed(false)} style={resetBtn}>Check again</button>
    </div>
  );

  const r = results[0];
  if (!r) return (
    <div style={card}>
      <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:4}}>Nothing to check</div>
      <button onClick={()=>setRevealed(false)} style={resetBtn}>Check again</button>
    </div>
  );
  if (r.win) return (
    <div style={card}>
      <img src={imgWinningYesterday} alt="Winning — you're making it look easy" style={{maxWidth:"100%",height:"auto",borderRadius:8,marginBottom:12}}/>
      <div style={{fontSize:17,fontWeight:700,color:"#16a34a",marginBottom:4}}>You won yesterday</div>
      <div style={{fontSize:13,color:"#166534"}}>
        {r.hasData ? r.completed+" of "+r.total+" touchpoints completed. " : "Nothing was due. "}Zero urgent Fulfillment Items.
        {r.streak>1 && <> That's a {r.streak}-day cadence streak.</>}
      </div>
      <button onClick={()=>setRevealed(false)} style={resetBtn}>Check again</button>
    </div>
  );
  const cadIssues = r.hasData ? r.items.length : 0;
  const totalIssues = cadIssues + r.urgentFIs.length;
  return (
    <div style={card}>
      <img src={imgNotQuiteYesterday} alt="Not quite — you're closer than you think, keep going" style={{maxWidth:"100%",height:"auto",borderRadius:8,marginBottom:12}}/>
      <div style={{fontSize:15,fontWeight:700,color:"#d97706",marginBottom:4}}>Not quite — {totalIssues} still open</div>
      <div style={{fontSize:12,color:"#92400e",marginBottom:12}}>
        {r.hasData && <>{r.completed} of {r.total} cadence touchpoints completed yesterday. </>}
        {r.urgentFIs.length>0 && <>{r.urgentFIs.length} Fulfillment Item{r.urgentFIs.length===1?"":"s"} currently urgent.</>}
      </div>
      <div style={{display:"flex",flexDirection:"column",gap:6,textAlign:"left",maxWidth:400,margin:"0 auto"}}>
        {cadIssues>0 && (
          <div style={{fontSize:11,fontWeight:600,color:"#92400e",textTransform:"uppercase",marginTop:4}}>Cadence</div>
        )}
        {r.hasData && r.items.map((it,i)=>(
          <div key={"cad"+i} style={{display:"flex",justifyContent:"space-between",padding:"6px 10px",background:"rgba(217,119,6,.06)",borderRadius:6}}>
            <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{it.account}</span>
            <span style={{fontSize:12,color:"#92400e"}}>{it.touchpoint}</span>
          </div>
        ))}
        {r.urgentFIs.length>0 && (
          <div style={{fontSize:11,fontWeight:600,color:"#92400e",textTransform:"uppercase",marginTop:4}}>Fulfillment Items</div>
        )}
        {r.urgentFIs.map((it,i)=>(
          <div key={"fi"+i} style={{display:"flex",justifyContent:"space-between",padding:"6px 10px",background:"rgba(217,119,6,.06)",borderRadius:6}}>
            <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{it.account}</span>
            <span style={{fontSize:12,color:"#92400e"}}>{it.func}</span>
          </div>
        ))}
      </div>
      <button onClick={()=>setRevealed(false)} style={resetBtn}>Check again</button>
    </div>
  );
}


// ── "What do I need to do to win today?" ────────────────────────────────
// Forward-looking companion to Did I Win Yesterday — an action checklist,
// not a verdict, so it's always shown expanded rather than click-to-reveal.
// Pulls together three sources into one place: cadence touchpoints due
// today or already overdue, calls scheduled today (excluding ones already
// resolved), and any currently-urgent Fulfillment Items — same fiIsUrgent
// matching already validated for Did I Win Yesterday.
function getMyTasksToday(csmName, cadenceFull, callRaw, fiRows, emailToAcct) {
  const csmNorm = norm(csmName) || csmName;
  const todayKey = dayKeyOffset(0);

  const cadenceItems = (cadenceFull||[]).filter(r => {
    const assignedRaw = String(r["Cadence Member: Assigned"]||"").trim();
    if (!assignedRaw) return false;
    if ((norm(assignedRaw)||assignedRaw) !== csmNorm) return false;
    if (String(r["Status"]||"").trim() !== "Open") return false;
    const due = new Date(r["Due Date/Time"]);
    if (isNaN(due)) return false;
    const dueKey = due.getFullYear()+"-"+String(due.getMonth()+1).padStart(2,"0")+"-"+String(due.getDate()).padStart(2,"0");
    const overdue = String(r["Overdue"]||"").trim()==="1";
    return dueKey===todayKey || overdue;
  }).map(r => ({
    account: String(r["Cadence Member: Account"]||"").trim(),
    touchpoint: String(r["Touchpoint: Touchpoint Name"]||"").trim(),
    overdue: String(r["Overdue"]||"").trim()==="1",
  })).sort((a,b) => (b.overdue?1:0)-(a.overdue?1:0));

  const seenCall = new Set();
  const callItems = [];
  (callRaw||[]).forEach(r => {
    const staffRaw = String(r["Staff Name"]||r["Staff"]||"").trim();
    if (!staffRaw) return;
    if ((norm(staffRaw)||staffRaw) !== csmNorm) return;
    const apptTime = String(r["Appointment Time"]||r["appointment_time"]||"").trim();
    if (!apptTime) return;
    const d = new Date(apptTime);
    if (isNaN(d)) return;
    const dKey = d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
    if (dKey !== todayKey) return;
    const status = String(r["Appointment Status"]||r["Status"]||"").toLowerCase().trim();
    if (status.includes("complet")||status.includes("cancel")||status.includes("no show")) return;
    const email = String(r["Client Email"]||r["email"]||"").toLowerCase().trim();
    const acctInfo = email ? emailToAcct[email] : null;
    const acctName = acctInfo ? acctInfo.account : (String(r["Service Name"]||"Call").trim());
    const key = acctName+"|"+apptTime;
    if (seenCall.has(key)) return;
    seenCall.add(key);
    callItems.push({account: acctName, time: d, service: String(r["Service Name"]||"").trim()});
  });
  callItems.sort((a,b) => a.time - b.time);

  const urgentFIs = (fiRows||[]).filter(r => {
    if (typeof fiIsUrgent !== "function" || !fiIsUrgent(r)) return false;
    const fiN = norm(r.fiOwner)||r.fiOwner, ofN = norm(r.ofOwner)||r.ofOwner;
    return fiN===csmNorm || ofN===csmNorm;
  });

  return {cadenceItems, callItems, urgentFIs, total: cadenceItems.length+callItems.length+urgentFIs.length};
}

function WhatDoINeedToWinToday({csms=[], cadenceFull=[], callRaw=[], fiRows=[], emailToAcct={}}) {
  const [revealed, setRevealed] = React.useState(false);
  const results = csms.map(c => ({name: c.name, ...getMyTasksToday(c.name, cadenceFull, callRaw, fiRows, emailToAcct)}));
  const isTeam = results.length > 1;
  const grandTotal = results.reduce((s,r)=>s+r.total,0);

  const card = {background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:16};
  const sectionLabel = {fontSize:11,fontWeight:600,color:"#808080",textTransform:"uppercase",letterSpacing:"0.04em",marginBottom:6,marginTop:12};
  const itemRow = {display:"flex",justifyContent:"space-between",padding:"6px 10px",background:"rgba(41,53,93,.03)",borderRadius:6,marginBottom:4};

  if (!revealed) return (
    <div style={{...card, textAlign:"center"}}>
      <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:4}}>🎯 What does {isTeam?"your team":"I"} need to do to win today?</div>
      <div style={{fontSize:12,color:"#808080",marginBottom:14}}>{grandTotal} thing{grandTotal===1?"":"s"} {isTeam?"across the team":"on deck"} — calls, cadence, and urgent Fulfillment Items</div>
      <button onClick={()=>setRevealed(true)}
        style={{padding:"10px 28px",borderRadius:20,border:"none",background:"#FF5000",color:"#fff",fontSize:14,fontWeight:700,cursor:"pointer"}}>
        Show me →
      </button>
    </div>
  );

  const resetBtn = {marginTop:14,padding:"6px 16px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#808080",fontSize:12,fontWeight:500,cursor:"pointer"};

  if (isTeam) {
    const sorted = [...results].sort((a,b) => b.total-a.total);
    return (
      <div style={card}>
        <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:2}}>🎯 What does your team need to do to win today?</div>
        <div style={{fontSize:12,color:"#808080",marginBottom:14}}>{grandTotal} thing{grandTotal===1?"":"s"} across the team — calls, cadence, and urgent Fulfillment Items</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))",gap:8}}>
          {sorted.map(r=>{
            const col = r.total===0 ? "#16a34a" : "#d97706";
            const bg  = r.total===0 ? "rgba(22,163,74,.06)" : "rgba(217,119,6,.06)";
            return (
              <div key={r.name} style={{background:bg,borderRadius:8,padding:"8px 12px",borderLeft:"3px solid "+col}}>
                <div style={{fontSize:12,fontWeight:600,color:"#29355D",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{dispName(r.name)}</div>
                <div style={{fontSize:12,color:col,fontWeight:500}}>
                  {r.total===0 ? "All clear" : [r.urgentFIs.length>0 && r.urgentFIs.length+" FI", r.cadenceItems.length>0 && r.cadenceItems.length+" cadence", r.callItems.length>0 && r.callItems.length+" call"+(r.callItems.length===1?"":"s")].filter(Boolean).join(" · ")}
                </div>
              </div>
            );
          })}
        </div>
        <div style={{textAlign:"center"}}><button onClick={()=>setRevealed(false)} style={resetBtn}>Collapse</button></div>
      </div>
    );
  }

  const r = results[0];
  if (!r || r.total===0) return (
    <div style={card}>
      <div style={{fontSize:15,fontWeight:700,color:"#16a34a",marginBottom:4}}>🎯 What do I need to do to win today?</div>
      <div style={{fontSize:13,color:"#166534"}}>Nothing outstanding — no calls, cadence, or urgent Fulfillment Items. Enjoy the clear day.</div>
      <button onClick={()=>setRevealed(false)} style={resetBtn}>Collapse</button>
    </div>
  );
  return (
    <div style={card}>
      <div style={{fontSize:15,fontWeight:700,color:"#29355D",marginBottom:2}}>🎯 What do I need to do to win today?</div>
      <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{r.total} thing{r.total===1?"":"s"} on deck</div>
      {r.urgentFIs.length>0 && <>
        <div style={sectionLabel}>📋 Urgent Fulfillment Items ({r.urgentFIs.length})</div>
        {r.urgentFIs.slice(0,6).map((it,i)=>(
          <div key={"fi"+i} style={itemRow}>
            <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{it.account}</span>
            <span style={{fontSize:12,color:"#808080"}}>{it.func}</span>
          </div>
        ))}
        {r.urgentFIs.length>6 && <div style={{fontSize:11,color:"#aaa"}}>+{r.urgentFIs.length-6} more</div>}
      </>}
      {r.cadenceItems.length>0 && <>
        <div style={sectionLabel}>✅ Cadence due or overdue ({r.cadenceItems.length})</div>
        {r.cadenceItems.slice(0,6).map((it,i)=>(
          <div key={"cad"+i} style={{...itemRow, background: it.overdue?"rgba(220,38,38,.06)":itemRow.background}}>
            <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{it.account}</span>
            <span style={{fontSize:12,color:it.overdue?"#dc2626":"#808080"}}>{it.overdue?"Overdue":it.touchpoint}</span>
          </div>
        ))}
        {r.cadenceItems.length>6 && <div style={{fontSize:11,color:"#aaa"}}>+{r.cadenceItems.length-6} more</div>}
      </>}
      {r.callItems.length>0 && <>
        <div style={sectionLabel}>📞 Calls today ({r.callItems.length})</div>
        {r.callItems.slice(0,6).map((it,i)=>(
          <div key={"call"+i} style={itemRow}>
            <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{it.account}</span>
            <span style={{fontSize:12,color:"#808080"}}>{it.time.toLocaleTimeString("en-US",{hour:"numeric",minute:"2-digit"})}</span>
          </div>
        ))}
        {r.callItems.length>6 && <div style={{fontSize:11,color:"#aaa"}}>+{r.callItems.length-6} more</div>}
      </>}
      <div style={{textAlign:"center"}}><button onClick={()=>setRevealed(false)} style={resetBtn}>Collapse</button></div>
    </div>
  );
}

function MyDashboard({csms=[], filterCoach="", filterCSM="", callData={},
  churnAlerts=[], qamc=[], qass=[], domoBoq=[], q3BobCur=[], q3Supp=[], rawRev=[], cadenceFull=[], onNavigate=()=>{}, onSetTrendsTab=()=>{}, onSetBobTab=()=>{}, cerAssigned=[], cerCompleted=[], fiRows=[], sfBobRows=[], callRaw=[], emailToAcct={}, acctCoverageByCsm={}, billingBobRows=[], billingSummaryRaw=[], managerCoaches=null, noActivityRows=[]}) {
  const [dashDateFilter, setDashDateFilter] = React.useState("today");
  const [dashCustomFrom, setDashCustomFrom] = React.useState("");
  const [dashCustomTo,   setDashCustomTo]   = React.useState("");
  const [alertFilter, setAlertFilter]       = React.useState("all");

  const pad  = n => String(n).padStart(2,"0");
  const pp   = p => p!=null?(p*100).toFixed(1)+"%":"--";
  const cc   = r => r==null?"#808080":r>=0.85?"#16a34a":r>=0.70?"#d97706":"#dc2626";
  const nsc  = r => r==null?"#808080":r<=0.05?"#16a34a":r<=0.10?"#d97706":"#dc2626";
  const fd   = n => "$"+Number(n||0).toLocaleString("en-US",{minimumFractionDigits:0,maximumFractionDigits:0});
  const fk   = n => n>=1000?"$"+(n/1000).toFixed(1).replace(/\.0$/,"")+"k":"$"+Math.round(n);
  const pf   = v => { const x=parseFloat(String(v||0).replace(/[$,]/g,"")); return isNaN(x)?0:x; };
  const gC   = (r,...ks) => { for(const k of ks){ if(r[k]!=null) return r[k]; } return null; };
  const lfSwap = n => { if(!n)return n; const p=n.split(","); return p.length===2?p[1].trim()+" "+p[0].trim():n; };

  const now          = new Date();

  // ── Calendar date boundaries (same logic as Calls tab) ────────────────────
  const getMon2  = d => { const dt=new Date(d); dt.setHours(0,0,0,0); const dy=dt.getDay(); dt.setDate(dt.getDate()-(dy===0?6:dy-1)); return dt; };
  const thisWkMon = getMon2(now);
  const thisWkSun = new Date(thisWkMon); thisWkSun.setDate(thisWkMon.getDate()+6); thisWkSun.setHours(23,59,59,999);
  const lastWkMon = new Date(thisWkMon); lastWkMon.setDate(thisWkMon.getDate()-7);
  const lastWkSun = new Date(thisWkMon); lastWkSun.setDate(thisWkMon.getDate()-1); lastWkSun.setHours(23,59,59,999);
  const lastMoStart = new Date(now.getFullYear(), now.getMonth()-1, 1);
  const lastMoEnd   = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59, 999);
  const curQ2   = Math.floor(now.getMonth()/3);
  const lastQSM = curQ2===0?9:(curQ2-1)*3;
  const lastQSY = curQ2===0?now.getFullYear()-1:now.getFullYear();
  const lastQStart = new Date(lastQSY, lastQSM, 1);
  const lastQEnd   = new Date(lastQSY, lastQSM+3, 0, 23, 59, 59, 999);
  const toD = s => { if(!s)return new Date(NaN); const p=String(s).split("-"); return p.length===3?new Date(+p[0],+p[1]-1,+p[2]):new Date(NaN); };

  const nextWkMon = new Date(thisWkMon); nextWkMon.setDate(thisWkMon.getDate()+7);
  const nextWkSun = new Date(nextWkMon); nextWkSun.setDate(nextWkMon.getDate()+6); nextWkSun.setHours(23,59,59,999);

  const dashDayTest = d => {
    const wd = toD(d);
    const tS = new Date(now.getFullYear(),now.getMonth(),now.getDate(),0,0,0);
    const tE = new Date(now.getFullYear(),now.getMonth(),now.getDate(),23,59,59);
    if (dashDateFilter==="today")     return wd>=tS && wd<=tE;
    if (dashDateFilter==="this_week") return wd>=thisWkMon && wd<=thisWkSun;
    if (dashDateFilter==="next_week") return wd>=nextWkMon && wd<=nextWkSun;
    if (dashDateFilter==="last_week") return wd>=lastWkMon  && wd<=lastWkSun;
    return wd>=tS && wd<=tE; // default today
  };

  const dashLabel =
    dashDateFilter==="today"     ? `Today — ${now.toLocaleDateString("en-US",{weekday:"long",month:"short",day:"numeric"})}` :
    dashDateFilter==="this_week" ? `This week (${thisWkMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${thisWkSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
    dashDateFilter==="next_week" ? `Next week (${nextWkMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${nextWkSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
    dashDateFilter==="last_week" ? `Last week (${lastWkMon.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${lastWkSun.toLocaleDateString("en-US",{month:"short",day:"numeric"})})` :
    `Today — ${now.toLocaleDateString("en-US",{weekday:"long",month:"short",day:"numeric"})}`;

  const coachName    = filterCoach?(COACHES.find(c=>c.e===filterCoach)||{}).n||"Team":"";
  const contextLabel = filterCSM?dispName(filterCSM):filterCoach?coachName+"'s Team":"All Teams";
  const contextIcon  = filterCSM?"👤":filterCoach?"👥":"🏢";
  const csmNames     = csms.map(c=>c.name);
  const myNoActivity = noActivityRows.filter(r => csmNames.some(n => norm(n)===r.csm || n===r.csm));
  const myNoActivityUrgent = myNoActivity.filter(r=>r.daysSinceLastCall>=30);
  // Same distinct re-engagement cadence called out on the Cadence tab —
  // mirrored here under No Activity since it's a closely related signal
  // (an account already flagged as going unengaged), not a duplicate of it.
  const myUnengagedCadence = (cadenceFull||[]).filter(r => {
    const assigned = String(r["Cadence Member: Assigned"]||"").trim();
    const isMyCsm = csmNames.some(n => norm(n)===norm(assigned) || n===assigned);
    // A coach can also be assigned an Unengaged Cadence touchpoint directly
    // (most commonly re-engagement outreach they handle personally, not
    // through a specific CSM) — those were being missed since this only
    // checked against the current CSM list.
    const coachMatch = COACHES.find(c => norm(c.n)===norm(assigned) || c.n===assigned);
    const isMyCoach = !filterCSM && coachMatch && (filterCoach ? coachMatch.e===filterCoach : managerCoaches ? managerCoaches.includes(coachMatch.e) : true);
    if (!isMyCsm && !isMyCoach) return false;
    return String(r["Cadence Member: Cadence Name"]||"").trim()==="CSM Unengaged Cadence" && String(r["Status"]||"").trim()==="Open";
  }).map(r => ({
    account: String(r["Cadence Member: Account"]||"").trim(),
    overdue: String(r["Overdue"]||"").trim()==="1",
  }));
  const todayStr     = now.getFullYear()+"-"+pad(now.getMonth()+1)+"-"+pad(now.getDate());
  const tmrDate      = new Date(now); tmrDate.setDate(now.getDate()+1);
  const tmrStr       = tmrDate.getFullYear()+"-"+pad(tmrDate.getMonth()+1)+"-"+pad(tmrDate.getDate());
  const getMon       = d => { const dt=new Date(d); dt.setHours(0,0,0,0); const dy=dt.getDay(); dt.setDate(dt.getDate()-(dy===0?6:dy-1)); return dt; };
  const weekMon      = getMon(now);
  const weekSun      = new Date(weekMon); weekSun.setDate(weekMon.getDate()+6); weekSun.setHours(23,59,59,999);
  const inWeek       = d => { const dt=new Date(d+"T00:00:00"); return dt>=weekMon&&dt<=weekSun; };

  const resolveKey = n => callData[n]?n:Object.keys(callData).find(k=>norm(k)===n)||n;

  const aggCalls = (dayTest) => {
    let completed=0,noShow=0,cancelled=0,scheduled=0;
    csmNames.forEach(n => {
      Object.entries(callData[resolveKey(n)]||{}).forEach(([day,svcs]) => {
        if (!dayTest(day)) return;
        Object.values(svcs).forEach(d => { completed+=(d.completed||0); noShow+=(d.noShow||0); cancelled+=(d.cancelled||0); scheduled+=(d.scheduled||0); });
      });
    });
    const resolved=completed+noShow;
    return {completed,noShow,cancelled,scheduled,total:completed+noShow+cancelled+scheduled,resolved,
      compRate:resolved>0?completed/resolved:null, nsRate:resolved>0?noShow/resolved:null};
  };
  const today = aggCalls(d=>d===todayStr);
  const tmrw  = aggCalls(d=>d===tmrStr);
  const week  = aggCalls(dashDayTest);  // uses selected date filter

  const csmFiltered = csmNames.map(n => {
    const key=resolveKey(n);
    let s=0,c=0,ns=0,can=0;
    Object.entries(callData[key]||{}).forEach(([day,svcs])=>{
      if(!dashDayTest(day)) return;
      Object.values(svcs).forEach(d=>{s+=d.scheduled||0;c+=d.completed||0;ns+=d.noShow||0;can+=d.cancelled||0;});
    });
    return {name:n,scheduled:s,completed:c,noShow:ns,cancelled:can,total:s+c+ns+can};
  }).filter(r=>r.total>0).sort((a,b)=>b.total-a.total);
  const csmToday = csmNames.map(n => {
    const key=resolveKey(n); const dd=(callData[key]||{})[todayStr]||{};
    let s=0,c=0,ns=0,can=0;
    Object.values(dd).forEach(d=>{s+=d.scheduled||0;c+=d.completed||0;ns+=d.noShow||0;can+=d.cancelled||0;});
    return {name:n,scheduled:s,completed:c,noShow:ns,cancelled:can,total:s+c+ns+can};
  }).filter(r=>r.total>0).sort((a,b)=>b.total-a.total);

  // Current Quarter Book of Business — sourced from the billing-based BoB data
  // (Beginning of Quarter + Month 1/2/3 Revenue), same source as the Book of
  // Business tab's "Current Quarter BoB (Billing)" view. Replaces the old Salesforce-based
  // join per direction to use the billing export as the source of truth.
  const boqMap = {};
  (Array.isArray(billingBobRows)?billingBobRows:[]).forEach(r => {
    if (!r.eid) return;
    boqMap[r.eid] = {eid:r.eid, csm:r.csm, acct:r.account, boq:r.boq, current:r.current, qtdCurrent:r.qtdCurrent, status:r.status, pacing:r.pacing, net: r.current-r.boq};
  });
  // Build a set of all normalized name variants for the filtered CSMs
  const csmNorms=new Set(csmNames.flatMap(n=>[norm(n),n.toLowerCase()].filter(Boolean)));

  // ── Fulfillment Items scoped to this view (own FIs OR onboarding forms) ────
  // No explicit "due date" field exists in the FI data (unlike Cadence's Due
  // Date/Time), so this isn't filtered by dashDateFilter the way calls/cadence
  // are — it shows everything currently open in scope, sorted worst-aging-first.
  const fiSource = fiRows || [];
  const myFI = fiSource.filter(r => {
    if (!filterCoach && !filterCSM) return true;
    const fiN = norm(r.fiOwner)||r.fiOwner, ofN = norm(r.ofOwner)||r.ofOwner;
    return csmNorms.has((fiN||"").toLowerCase()) || csmNorms.has((ofN||"").toLowerCase());
  });
  const myFISocial  = myFI.filter(r=>r.fiType==="Social FI").length;
  const myFIWebsite = myFI.filter(r=>r.fiType==="Website FI").length;
  const myFIUrgent  = (typeof fiIsUrgent === "function" ? myFI.filter(fiIsUrgent) : []).sort((a,b)=>b.aging-a.aging);
  const myFIAging   = [...myFI].sort((a,b)=>b.aging-a.aging).slice(0,5);

  // ── CER processing — current calendar quarter ───────────────────────────────
  const curQLabel = "Q"+(Math.floor(now.getMonth()/3)+1);  // current calendar quarter, e.g. "Q4"
  const cerQM     = Math.floor(now.getMonth()/3)*3;      // first month of the current calendar quarter
  const cerQStart = new Date(now.getFullYear(), cerQM, 1);
  const cerQEnd   = new Date(now.getFullYear(), cerQM+3, 0, 23, 59, 59);
  const inCerQ    = d => d instanceof Date && !isNaN(d) && d>=cerQStart && d<=cerQEnd;
  const parseDate = s => { if(!s) return null; const d=new Date(s); return isNaN(d)?null:d; };
  // Normalize coach name: strip spaces, lowercase
  const normCoach = n => String(n||"").replace(/\s/g,"").toLowerCase();
  const coachKeys = filterCoach ? new Set([normCoach(COACHES.find(c=>c.e===filterCoach)?.n||"")]) : null;
  const csmNameSet = new Set(csmNames.map(n=>norm(n)));

  const filterCER = (rows, dateField) => rows.filter(r => {
    const d = parseDate(r[dateField]||r["Form Start Date"]||r["Form End Date"]||"");
    if (!inCerQ(d)) return false;
    // Match by CSM owner first
    const owner = norm(String(r["Client Engagement Roadmap: Owner Name"]||r["Owner Name"]||"").trim());
    if (owner && csmNameSet.has(owner)) return true;
    // Fall back to coach name match
    const coach = normCoach(r["CSM Coach Name"]||r["Coach"]||"");
    if (coachKeys && coachKeys.has(coach)) return true;
    if (!filterCoach && !filterCSM) return true; // org view: include all
    return false;
  });

  const cerAssignedQ  = filterCER(cerAssigned,  "Form Start Date");
  const cerCompletedQ = filterCER(cerCompleted, "Form End Date");

  // Status breakdown from assigned rows (has full status field)
  const cerInProgress = cerAssignedQ.filter(r=>r["Status"]==="In Progress").length;
  const cerNew        = cerAssignedQ.filter(r=>r["Status"]==="New").length;
  const cerOnHold     = cerAssignedQ.filter(r=>r["Status"]==="On Hold").length;
  const cerCompRate   = cerAssignedQ.length>0 ? cerCompletedQ.length/cerAssignedQ.length : null;

  // ── Parse cadenceFull rows (needs csmNorms + dashDayTest, both defined above) ──
  const parseCadRow = r => {
    const assigned = String(r["Cadence Member: Assigned"]||r["Assigned"]||"").trim();
    const account  = String(r["Cadence Member: Account"]||r["Account"]||"").trim();
    const status   = String(r["Status"]||"").trim();
    const overdue  = String(r["Overdue"]||"").trim()==="1";
    const dateRaw  = String(r["Due Date/Time"]||r["Due Date"]||"").trim();
    const touchpoint   = String(r["Touchpoint: Touchpoint Name"]||"").trim();
    const cadenceName  = String(r["Cadence Member: Cadence Name"]||"").trim();
    let dueDate = null;
    if (dateRaw) { const d=new Date(dateRaw); if (!isNaN(d)) dueDate=d; }
    return {assigned:norm(assigned)||assigned, account, status, overdue, dueDate, dateRaw, touchpoint, cadenceName};
  };
  // Dedup: same key CadenceView uses — this raw export can carry literal
  // duplicate rows for the same real touchpoint (repeated/appended pulls),
  // which otherwise inflates every count on this card.
  const seenCadRow = new Set();
  const myCadRows = (Array.isArray(cadenceFull)?cadenceFull:[]).map(parseCadRow).filter(r => {
    if (!r.assigned) return false;
    if (!(csmNorms.has(r.assigned)||csmNorms.has(norm(r.assigned)))) return false;
    const key = [r.assigned, r.account, r.touchpoint, r.dateRaw, r.status, r.cadenceName].join("|");
    if (seenCadRow.has(key)) return false;
    seenCadRow.add(key);
    return true;
  });
  const toDayKey = d => d?d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0"):null;

  // Accounts called in this period — same email-based join as the Calls
  // tab's "Recent Calls with account details" table, scoped down to just
  // this CSM/coach and the selected date window.
  const myCallAccts = (() => {
    const seen = new Set();
    const accts = [];
    (callRaw||[]).forEach(r => {
      const staffRaw = String(r["Staff Name"]||r["Staff"]||"").trim();
      if (!staffRaw) return;
      const csmName = norm(staffRaw) || staffRaw;
      if (!(csmNorms.has(csmName)||csmNorms.has(norm(csmName)))) return;
      const apptTime = String(r["Appointment Time"]||r["appointment_time"]||"").trim();
      if (!apptTime) return;
      const d = new Date(apptTime);
      if (isNaN(d) || !dashDayTest(toDayKey(d))) return;
      const email = String(r["Client Email"]||r["email"]||"").toLowerCase().trim();
      const acctInfo = email ? emailToAcct[email] : null;
      if (!acctInfo) return;
      if (seen.has(acctInfo.account)) return;
      seen.add(acctInfo.account);
      accts.push(acctInfo.account);
    });
    return accts;
  })();

  const cadDueInWindow     = myCadRows.filter(r=>r.status==="Open"&&r.dueDate&&dashDayTest(toDayKey(r.dueDate)));
  const cadCompleted       = myCadRows.filter(r=>r.status==="Completed"&&r.dueDate&&dashDayTest(toDayKey(r.dueDate)));
  const cadSkipped         = myCadRows.filter(r=>r.status==="Skipped"&&r.dueDate&&dashDayTest(toDayKey(r.dueDate)));
  const cadOpenAll         = myCadRows.filter(r=>r.status==="Open");
  // Overdue is ALWAYS computed regardless of the selected period (Today/This
  // week/etc.) — a past-due touchpoint doesn't stop being past due just
  // because you're looking at a different window. Matches the Cadence page.
  const cadOverdueAll      = myCadRows.filter(r=>r.status==="Open"&&r.overdue);
  const cadAccountsInWindow = new Set(cadDueInWindow.map(r=>r.account).filter(Boolean));

  const bobRows=Object.values(boqMap).filter(b=>{
    const i = lk(norm(b.csm)) || lk(b.csm);
    if (managerCoaches && !(i && managerCoaches.includes(i.c))) return false;
    if (filterCoach && (i && i.c) !== filterCoach) return false;
    if (filterCSM && norm(b.csm) !== filterCSM && b.csm !== filterCSM) return false;
    return true;
  });
  const totalAccts=bobRows.length;
  // Account coverage — same CSM scope as bobRows above (direct ROSTER-based
  // coach/CSM matching), not csmNames (buildCSMs()'s roster, which can miss
  // a CSM who has billing accounts but no other tracked activity this
  // period) — otherwise this card and the Current Quarter BoB card disagree on totals.
  const coverageCsmSet = new Set(bobRows.map(b=>b.csm));
  const myCoverage = [...coverageCsmSet].reduce((acc, n) => {
    const c = acctCoverageByCsm[norm(n)] || acctCoverageByCsm[n];
    if (!c) return acc;
    acc.bobAccts += c.bobAccts; acc.cadenceAccts += c.cadenceAccts; acc.onboardingAccts += c.onboardingAccts;
    acc.activeAccts += c.activeAccts||0; acc.reactiveAccts += c.reactiveAccts||0;
    return acc;
  }, {bobAccts:0, cadenceAccts:0, onboardingAccts:0, activeAccts:0, reactiveAccts:0});
  const totalBoq=bobRows.reduce((s,b)=>s+b.boq,0);
  const totalCur=bobRows.reduce((s,b)=>s+b.current,0);           // paced (carry-forward assumption included)
  const totalQtdCur=bobRows.reduce((s,b)=>s+b.qtdCurrent,0);      // confirmed-only, no pacing assumption
  const totalRet=totalBoq>0?totalCur/totalBoq:null;               // paced retention
  const _domoMy = domoRetention(parseDomoSummaryRows(billingSummaryRaw).filter(r=>new Set(bobRows.map(b=>b.csm)).has(r.csm)));
  const totalQtdRet=_domoMy ? _domoMy.ret : (totalBoq>0?totalQtdCur/totalBoq:null);         // Domo's retention (last closed month)
  const retColor=r=>r==null?"#808080":r>=0.9095?"#16a34a":r>=0.845?"#d97706":"#dc2626";
  const pacingRowsMy = bobRows.filter(b=>b.pacing);
  const pacingCountMy = pacingRowsMy.length;
  const pacingDollarsMy = pacingRowsMy.reduce((s,b)=>s+b.current, 0);

  // Increase/Decrease/Cancel — reuse the SAME status classification as the
  // Book of Business (Billing) tab (net dollar change vs Beginning of
  // Quarter), rather than re-deriving it here with a separate threshold.
  const bobAlerts=[];
  let totalIncreaseCount=0, totalIncreaseMrr=0, totalDecreaseMrr=0, totalCancelMrr=0;
  bobRows.forEach(b=>{
    const cur=b.current;
    if (b.status==="Lost") { bobAlerts.push({csm:b.csm,acct:b.acct,type:"Cancel",boq:b.boq,cur:0}); totalCancelMrr+=b.boq; }
    else if (b.status==="Decrease") { bobAlerts.push({csm:b.csm,acct:b.acct,type:"Decrease",boq:b.boq,cur}); totalDecreaseMrr+=Math.abs(cur-b.boq); }
    else if (b.status==="Increase") { bobAlerts.push({csm:b.csm,acct:b.acct,type:"Increase",boq:b.boq,cur}); totalIncreaseCount++; totalIncreaseMrr+=(cur-b.boq); }
  });

  const cancelAlerts=[...bobAlerts];
  csmNames.forEach(n=>{
    const c=csms.find(x=>x.name===n); if(!c) return;
    (c.bobMch||[]).forEach(acct=>{ if(!cancelAlerts.some(a=>a.acct===acct)) cancelAlerts.push({csm:dispName(n),acct,type:"MC"}); });
    (c.bobBch||[]).forEach(acct=>{ if(!cancelAlerts.some(a=>a.acct===acct)) cancelAlerts.push({csm:dispName(n),acct,type:"BC"}); });
  });
  (Array.isArray(churnAlerts)?churnAlerts:[]).forEach(a=>{
    const matched=csms.find(c=>norm(c.name)===norm(a.csm||""));
    if(matched&&!cancelAlerts.some(x=>x.acct===(a.acct||a.account||"")))
      cancelAlerts.push({csm:dispName(matched.name),acct:a.acct||a.account||"",type:"Alert",mrr:a.mrr});
  });

  // Cadence summary from cadenceFull (replaces old csms[].cadCount)
  const cadTotal    = myCadRows.length;
  const cadDone     = cadCompleted.length;
  const cadPct      = cadTotal>0 ? cadDone/cadTotal : null;
  const overdueCSMs = csmNames.map(n => {
    const nNorm = norm(n)||n;
    const myOver = myCadRows.filter(r=>(r.assigned===nNorm||norm(r.assigned)===nNorm) && r.status==="Open" && r.overdue);
    return {name:n, overdueCount:myOver.length};
  }).filter(c=>c.overdueCount>0).sort((a,b)=>b.overdueCount-a.overdueCount);

  // Revenue: same logic as Revenue tab — filter rawRev by CSM, compute current-quarter totals
  const revRows = rawRev.map(r => {
    const csmRaw = String(r["CSM Name"]||r["csm_name"]||r["Staff Name"]||"").trim();
    const csm = norm(csmRaw)||csmRaw;
    const mrr = parseFloat(String(r["MRR $ Added"]||r["MRR $"]||r["MRR"]||0).replace(/[$,]/g,""))||0;
    const otr = parseFloat(String(r["OTR $ Added"]||r["OTR $"]||r["OTR"]||0).replace(/[$,]/g,""))||0;
    // Computed directly from mrr + otr rather than trusting "Total Revenue
    // Added" — that derived column can be left blank on a submission even
    // when OTR/MRR are correctly filled in, silently dropping real revenue.
    const tot = mrr + otr;
    const nr  = (r["Non-Revenue Integrations"]||"").trim();
    const qtr = (r["Quarter for Consideration"]||r["Quarter"]||"").trim();
    return {csm, mrr, otr, tot, nr, qtr};
  }).filter(r => {
    if (!r.csm) return false;
    // Filter to the current quarter (e.g. "Q4 2026"); rows with no quarter listed are kept
    if (r.qtr) {
      const yr = r.qtr.match(/(\d{4})/);
      if (!r.qtr.toUpperCase().includes(curQLabel) || (yr && +yr[1] !== now.getFullYear())) return false;
    }
    return csmNorms.has(r.csm) || csmNorms.has(norm(r.csm));
  });
  const totalRevMrr = revRows.reduce((s,r)=>s+r.mrr,0);
  const totalRevOtr = revRows.reduce((s,r)=>s+r.otr,0);
  const totalRevTot = revRows.reduce((s,r)=>s+r.tot,0);
  const totalRevSubs = revRows.length;
  const mrrSubs = revRows.filter(r=>r.mrr>0).length;
  const otrSubs = revRows.filter(r=>r.otr>0).length;
  const nonRevSubs = revRows.filter(r=>r.nr).length;

  const card={background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:16};
  const lbl={fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:600,letterSpacing:"0.05em",marginBottom:8,display:"block"};
  const StatTile=({label,value,sub,col="#29355D",bar=null})=>(
    <div style={{background:"#fff",borderRadius:12,padding:"14px 18px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",borderTop:"3px solid "+col}}>
      <div style={lbl}>{label}</div>
      <div style={{fontSize:24,fontWeight:700,color:col,lineHeight:1,marginBottom:4}}>{value}</div>
      {bar!=null&&<div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,overflow:"hidden",margin:"6px 0"}}><div style={{width:Math.min(bar*100,100).toFixed(1)+"%",height:"100%",background:col,borderRadius:3}}/></div>}
      {sub&&<div style={{fontSize:13,color:"#808080",marginTop:2}}>{sub}</div>}
    </div>
  );

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      {/* Header */}
      <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",marginBottom:20,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:22,fontWeight:700,color:"#29355D"}}>{contextIcon} {contextLabel}</div>
          <div style={{fontSize:12,color:"#808080",marginTop:3}}>{csms.length} CSM{csms.length!==1?"s":""} · {totalAccts} accounts · {now.toLocaleDateString("en-US",{weekday:"long",month:"long",day:"numeric",year:"numeric"})}</div>
        </div>
        {!filterCoach&&!filterCSM&&<div style={{fontSize:12,color:"#808080",background:"rgba(41,53,93,.05)",borderRadius:8,padding:"8px 14px",border:"0.5px solid rgba(41,53,93,.1)"}}>💡 Select a coach or CSM from the filters above to see their individual view</div>}
      </div>

      <DidIWinYesterday csms={csms} cadenceFull={cadenceFull} fiRows={fiRows}/>
      <WhatDoINeedToWinToday csms={csms} cadenceFull={cadenceFull} callRaw={callRaw} fiRows={fiRows} emailToAcct={emailToAcct}/>

      {/* Accounts with No Activity — urgent, always shown first regardless of date filter */}
      {myNoActivity.length>0 && (
        <div style={{cursor:"pointer",background:"rgba(220,38,38,.07)",border:"1.5px solid rgba(220,38,38,.4)",borderRadius:12,padding:"14px 20px",marginBottom:16}} onClick={()=>onNavigate("no_activity")}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
            <div>
              <div style={{fontSize:15,fontWeight:700,color:"#7f1d1d"}}>🚨 {myNoActivity.length} account{myNoActivity.length===1?"":"s"} with no activity — needs immediate attention</div>
              {myNoActivityUrgent.length>0 && <div style={{fontSize:12,color:"#991b1b",marginTop:2}}>{myNoActivityUrgent.length} of those {myNoActivityUrgent.length===1?"is":"are"} 30+ days since last call</div>}
            </div>
            <span style={{fontSize:12,color:"#dc2626",fontWeight:600,whiteSpace:"nowrap"}}>View list →</span>
          </div>
          <div style={{marginTop:8,fontSize:12,color:"#7f1d1d"}}>
            {[...myNoActivity].sort((a,b)=>b.daysSinceLastCall-a.daysSinceLastCall).slice(0,3).map(r=>r.account).join(", ")}
            {myNoActivity.length>3 && ` (+${myNoActivity.length-3} more)`}
          </div>
        </div>
      )}

      {/* Unengaged Cadence — related to No Activity above, but a distinct signal */}
      {myUnengagedCadence.length>0 && (
        <div style={{background:"rgba(217,119,6,.06)",border:"0.5px solid rgba(217,119,6,.35)",borderRadius:12,padding:"14px 20px",marginBottom:16,cursor:"pointer"}} onClick={()=>onNavigate("cadence")}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
            <div style={{fontSize:14,fontWeight:700,color:"#7f1d1d"}}>📵 {myUnengagedCadence.length} account{myUnengagedCadence.length===1?"":"s"} in the Unengaged Cadence</div>
            <span style={{fontSize:12,color:"#d97706",fontWeight:600,whiteSpace:"nowrap"}}>View cadence →</span>
          </div>
          <div style={{marginTop:6,fontSize:12,color:"#92400e"}}>
            {myUnengagedCadence.slice(0,3).map(r=>r.account+(r.overdue?" (overdue)":"")).join(", ")}
            {myUnengagedCadence.length>3 && ` (+${myUnengagedCadence.length-3} more)`}
          </div>
        </div>
      )}

      {/* Date filter pills */}
      <div style={{display:"flex",alignItems:"center",gap:6,marginBottom:16,flexWrap:"wrap"}}>
        {[["last_week","Last week"],["today","Today"],["this_week","This week"],["next_week","Next week"]
        ].map(([v,l])=>(
          <button key={v} onClick={()=>setDashDateFilter(v)}
            style={{padding:"5px 12px",borderRadius:20,border:"0.5px solid "+(dashDateFilter===v?"#29355D":"rgba(41,53,93,.2)"),
              background:dashDateFilter===v?"#29355D":"#fff",color:dashDateFilter===v?"#fff":"#808080",
              fontSize:12,fontWeight:dashDateFilter===v?600:400,cursor:"pointer",whiteSpace:"nowrap"}}>
            {l}
          </button>
        ))}

        <span style={{fontSize:13,color:"#808080",marginLeft:4}}>{dashLabel}</span>
      </div>



      {/* Activity cards: Calls | Cadence touchpoints | Clients worked | Fulfillment Items */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,minmax(0,1fr))",gap:12,marginBottom:16}}>

        {/* Fulfillment Items */}
        <div style={card}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8,cursor:"pointer"}} onClick={()=>onNavigate("fi")}>
            <span style={lbl}>📋 Fulfillment Items{myFIUrgent.length>0 && <span style={{marginLeft:6,fontSize:11,fontWeight:700,padding:"1px 6px",borderRadius:20,background:"#dc2626",color:"#fff"}}>🚨 {myFIUrgent.length}</span>}</span>
            <span style={{fontSize:12,color:"#5378FC",fontWeight:500}}>View details →</span>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8,marginBottom:10}}>
            <div><div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Total</div><div style={{fontSize:20,fontWeight:500,color:"var(--text-primary)"}}>{myFI.length}</div></div>
            <div><div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Social</div><div style={{fontSize:20,fontWeight:500,color:"#d97706"}}>{myFISocial}</div></div>
            <div><div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Website</div><div style={{fontSize:20,fontWeight:500,color:"#2a78d6"}}>{myFIWebsite}</div></div>
          </div>
          {myFIUrgent.length>0 ? (
            <div style={{fontSize:11,color:"#dc2626",marginTop:6,fontWeight:600}}>
              🚨 {myFIUrgent[0].account} — {FI_ALWAYS_URGENT_FUNCTIONS.has(myFIUrgent[0].func) ? "Unengaged" : myFIUrgent[0].func+", "+myFIUrgent[0].aging.toFixed(1)+"d"}
              {myFIUrgent.length>1 && <span style={{color:"#991b1b",fontWeight:400}}> (+{myFIUrgent.length-1} more urgent)</span>}
            </div>
          ) : myFIAging.length>0 ? (
            <div style={{fontSize:11,color:"var(--text-secondary)",marginTop:6}}>
              Oldest in current function: <b style={{color:"#29355D"}}>{myFIAging[0].account}</b> ({myFIAging[0].aging.toFixed(1)}d)
            </div>
          ) : (
            <div style={{fontSize:12,color:"var(--text-secondary)",textAlign:"center",padding:"8px 0"}}>No Fulfillment Items in scope</div>
          )}
        </div>

        {/* Calls */}
        <div style={card}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8,cursor:"pointer"}} onClick={()=>onNavigate("calls")}>
            <span style={lbl}>📞 Calls — {dashLabel}</span>
            <span style={{fontSize:12,color:"#5378FC",fontWeight:500}}>View details →</span>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:8,marginBottom:10}}>
            {[{l:"Booked",v:week.total,c:"var(--text-primary)"},{l:"Completed",v:week.completed,c:"#16a34a"},
              {l:"No Shows",v:week.noShow,c:week.noShow>0?"#dc2626":"var(--text-secondary)"},
              {l:"Cancelled",v:week.cancelled,c:week.cancelled>0?"#d97706":"var(--text-secondary)"}].map(m=>(
              <div key={m.l}><div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>{m.l}</div><div style={{fontSize:20,fontWeight:500,color:m.c}}>{m.v}</div></div>
            ))}
          </div>
          {week.compRate!=null&&<>
            <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
              <span style={{fontSize:13,color:"var(--text-secondary)"}}>Completion rate <span style={{fontSize:12,color:"var(--text-muted)",fontWeight:400}}>(of resolved)</span></span>
              <span style={{fontSize:13,fontWeight:500,color:cc(week.compRate)}}>{pp(week.compRate)}</span>
            </div>
            <div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,overflow:"hidden"}}>
              <div style={{width:(week.compRate*100).toFixed(1)+"%",height:"100%",background:cc(week.compRate),borderRadius:3}}/>
            </div>
            <div style={{fontSize:12,color:"var(--text-secondary)",marginTop:5}}>
              No-show: <span style={{color:nsc(week.nsRate),fontWeight:500}}>{pp(week.nsRate)}</span>
              {week.scheduled>0&&<span style={{color:"#5378FC",marginLeft:8}}>{week.scheduled} scheduled</span>}
            </div>
          </>}
          {week.total===0&&<div style={{fontSize:12,color:"var(--text-secondary)",textAlign:"center",padding:"8px 0"}}>No call data for this period</div>}
          {myCallAccts.length>0 && (
            <div style={{fontSize:11,color:"var(--text-secondary)",marginTop:8,paddingTop:8,borderTop:"0.5px solid var(--border)"}}>
              {myCallAccts.slice(0,3).join(", ")}
              {myCallAccts.length>3 && <span> (+{myCallAccts.length-3} more)</span>}
            </div>
          )}
        </div>

        {/* Cadence touchpoints */}
        <div style={card}>
          <div style={{cursor:"pointer"}} onClick={()=>onNavigate("cadence")}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:cadOverdueAll.length>0?4:8}}>
              <span style={lbl}>✅ Cadence touchpoints — {dashLabel}</span>
              <span style={{fontSize:12,color:"#5378FC",fontWeight:500}}>View details →</span>
            </div>
            {cadOverdueAll.length>0 && (
              <div style={{marginBottom:8}}>
                <span style={{fontSize:11,fontWeight:700,padding:"1px 6px",borderRadius:20,background:"#dc2626",color:"#fff"}}>🚨 {cadOverdueAll.length}</span>
              </div>
            )}
          </div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:8}}>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Due</div>
              <div style={{fontSize:20,fontWeight:500,color:"var(--text-primary)"}}>{cadDueInWindow.length}</div>
            </div>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Completed</div>
              <div style={{fontSize:20,fontWeight:500,color:"#16a34a"}}>{cadCompleted.length}</div>
            </div>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Open</div>
              <div style={{fontSize:20,fontWeight:500,color:"var(--text-primary)"}}>{cadOpenAll.length}</div>
            </div>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Overdue</div>
              <div style={{fontSize:20,fontWeight:500,color:cadOverdueAll.length>0?"#dc2626":"var(--text-primary)"}}>{cadOverdueAll.length}</div>
            </div>
          </div>
          {cadOverdueAll.length>0 ? (() => {
            const uniqueAccts = [...new Set(cadOverdueAll.map(r=>r.account).filter(Boolean))];
            return (
              <div style={{fontSize:11,color:"#dc2626",marginTop:8,fontWeight:600}}>
                🚨 {uniqueAccts[0]}
                {uniqueAccts.length>1 && <span style={{color:"#991b1b",fontWeight:400}}> (+{uniqueAccts.length-1} more overdue)</span>}
              </div>
            );
          })() : cadTotal===0 ? (
            <div style={{fontSize:12,color:"var(--text-secondary)",textAlign:"center",padding:"8px 0",marginTop:8}}>No cadence data loaded yet</div>
          ) : null}
        </div>

        {/* Clients touched */}
        <div style={card}>
          <span style={lbl}>👥 Clients touched — {dashLabel}</span>
          <div style={{marginBottom:8}}>
            <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Total touchpoints</div>
            <div style={{fontSize:32,fontWeight:500,color:"var(--text-primary)"}}>{week.total + cadDueInWindow.length + cadOverdueAll.length}</div>
            <div style={{fontSize:13,color:"var(--text-secondary)",marginTop:4}}>calls + cadence due + cadence overdue</div>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8,marginTop:10,paddingTop:10,borderTop:"0.5px solid var(--border)"}}>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Calls</div>
              <div style={{fontSize:18,fontWeight:500,color:"#5378FC"}}>{week.total}</div>
            </div>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Cadence due</div>
              <div style={{fontSize:18,fontWeight:500,color:"#6366f1"}}>{cadDueInWindow.length}</div>
            </div>
            <div>
              <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Cadence overdue</div>
              <div style={{fontSize:18,fontWeight:500,color:cadOverdueAll.length>0?"#dc2626":"var(--text-primary)"}}>{cadOverdueAll.length}</div>
            </div>
          </div>
        </div>

      </div>



      {/* CER card */}
      <div style={card}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,cursor:"pointer"}} onClick={()=>onNavigate("cers")}>
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <span style={{fontSize:13}}>📋</span>
            <span style={lbl}>Client Engagement Roadmaps — Q{Math.floor(now.getMonth()/3)+1} {now.getFullYear()}</span>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:10}}>
            <span style={{fontSize:13,color:"var(--text-secondary)",background:"var(--surface-1)",border:"0.5px solid var(--border)",padding:"2px 10px",borderRadius:20}}>Jul 1 – Sep 30</span>
            <span style={{fontSize:12,color:"#5378FC",fontWeight:500}}>View details →</span>
          </div>
        </div>
        {cerAssignedQ.length>0||cerCompletedQ.length>0?(
          <>
            <div style={{display:"grid",gridTemplateColumns:"repeat(3,minmax(0,1fr))",gap:12,marginBottom:14}}>
              <div style={{background:"var(--surface-1)",border:"0.5px solid var(--border)",borderTop:"3px solid #29355D",borderRadius:12,padding:"12px 16px"}}>
                <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:4}}>Assigned</div>
                <div style={{fontSize:24,fontWeight:500,color:"var(--text-primary)",lineHeight:1,marginBottom:3}}>{cerAssignedQ.length}</div>
                <div style={{fontSize:12,color:"var(--text-muted)"}}>form start in {curQLabel}</div>
              </div>
              <div style={{background:"var(--surface-1)",border:"0.5px solid var(--border)",borderTop:"3px solid #16a34a",borderRadius:12,padding:"12px 16px"}}>
                <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:4}}>Completed</div>
                <div style={{fontSize:24,fontWeight:500,color:"#16a34a",lineHeight:1,marginBottom:3}}>{cerCompletedQ.length}</div>
                <div style={{fontSize:12,color:"var(--text-muted)"}}>form end in {curQLabel}</div>
              </div>
              <div style={{background:"var(--surface-1)",border:"0.5px solid var(--border)",borderTop:"3px solid #d97706",borderRadius:12,padding:"12px 16px"}}>
                <div style={{fontSize:12,color:"var(--text-secondary)",fontWeight:500,textTransform:"uppercase",marginBottom:4}}>In progress / New</div>
                <div style={{fontSize:24,fontWeight:500,color:"#d97706",lineHeight:1,marginBottom:3}}>{cerInProgress+cerNew+cerOnHold}</div>
                <div style={{fontSize:12,color:"var(--text-muted)"}}>open + on hold + new</div>
              </div>
            </div>
            <div style={{borderTop:"0.5px solid rgba(41,53,93,.08)",paddingTop:12,display:"flex",gap:8,flexWrap:"wrap"}}>
              {cerCompletedQ.length>0&&<span style={{display:"inline-flex",alignItems:"center",gap:4,fontSize:13,padding:"3px 10px",borderRadius:20,background:"rgba(22,163,74,.08)",color:"#15803d",border:"0.5px solid rgba(22,163,74,.2)"}}>✓ Completed {cerCompletedQ.length}</span>}
              {cerInProgress>0&&<span style={{display:"inline-flex",alignItems:"center",gap:4,fontSize:13,padding:"3px 10px",borderRadius:20,background:"rgba(217,119,6,.08)",color:"#b45309",border:"0.5px solid rgba(217,119,6,.2)"}}>⟳ In progress {cerInProgress}</span>}
              {cerNew>0&&<span style={{display:"inline-flex",alignItems:"center",gap:4,fontSize:13,padding:"3px 10px",borderRadius:20,background:"rgba(41,53,93,.06)",color:"#808080",border:"0.5px solid rgba(41,53,93,.15)"}}>◦ New {cerNew}</span>}
              {cerOnHold>0&&<span style={{display:"inline-flex",alignItems:"center",gap:4,fontSize:13,padding:"3px 10px",borderRadius:20,background:"rgba(41,53,93,.06)",color:"#808080",border:"0.5px solid rgba(41,53,93,.15)"}}>⏸ On hold {cerOnHold}</span>}
            </div>
          </>
        ):(
          <div style={{fontSize:12,color:"var(--text-secondary)",textAlign:"center",padding:"16px 0"}}>No CER data loaded yet</div>
        )}
      </div>

      {/* Current Quarter Book of Business */}
      <div style={{...card,marginBottom:16}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8,cursor:"pointer"}} onClick={()=>{onSetBobTab("billing");onNavigate("bob");}}>
            <span style={lbl}>📋 Current Quarter Book of Business</span>
            <span style={{fontSize:12,color:"#5378FC",fontWeight:500}}>View details →</span>
          </div>
          {totalAccts>0?(<>
            {/* Top row: key metrics */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:10,marginBottom:14}}>
              <div><div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Accounts</div><div style={{fontSize:22,fontWeight:700,color:"#29355D"}}>{totalAccts}</div></div>
              <div><div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>QTD Retention</div><div style={{fontSize:22,fontWeight:700,color:retColor(totalQtdRet)}}>{totalQtdRet!=null?(totalQtdRet*100).toFixed(1)+"%":"--"}</div><div style={{fontSize:12,color:"#808080"}}>goal 91%</div></div>
              <div style={{padding:"8px 10px",background:"rgba(217,119,6,.06)",border:"0.5px dashed #d97706",borderRadius:8}}><div style={{fontSize:12,color:"#92400e",marginBottom:2}}><i className="ti ti-clock" style={{fontSize:11,verticalAlign:"-1px"}}/> Paced Retention</div><div style={{fontSize:18,fontWeight:700,color:"#d97706"}}>{totalRet!=null?(totalRet*100).toFixed(1)+"%":"--"}</div><div style={{fontSize:11,color:"#b45309"}}>{pacingCountMy} unbilled ({fk(pacingDollarsMy)})</div></div>
              <div style={{padding:"8px 10px",background:"rgba(41,53,93,.04)",borderRadius:8}}><div style={{fontSize:12,color:"#808080",marginBottom:2}}>BOQ</div><div style={{fontSize:16,fontWeight:700,color:"#5378FC"}}>{fk(totalBoq)}</div></div>
              <div style={{padding:"8px 10px",background:"rgba(41,53,93,.04)",borderRadius:8}}><div style={{fontSize:12,color:"#808080",marginBottom:2}}>Current (paced)</div><div style={{fontSize:16,fontWeight:700,color:"#29355D"}}>{fk(totalCur)}</div></div>
            </div>
            {/* Account Increases, Decreases & Cancels */}
            <div style={{marginBottom:8}}><div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:600,letterSpacing:"0.05em"}}>Account Increases, Decreases, &amp; Cancels</div><div style={{fontSize:12,color:"#aaa",marginTop:2}}>Change in MRR during current quarter</div></div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10,marginBottom:12}}>
              {/* Increases — green */}
              <div style={{padding:"12px 14px",background:"rgba(22,163,74,.06)",borderRadius:8,border:"0.5px solid rgba(22,163,74,.25)"}}>
                <div style={{fontSize:12,color:"#15803d",fontWeight:600,textTransform:"uppercase",marginBottom:6,letterSpacing:"0.04em"}}>↑ Account Increases</div>
                <div style={{fontSize:22,fontWeight:700,color:"#15803d",marginBottom:2}}>{totalIncreaseCount}</div>
                <div style={{fontSize:14,fontWeight:700,color:"#15803d",marginBottom:6}}>+{fk(totalIncreaseMrr)}</div>
                <div style={{fontSize:12,color:"#166534"}}>accounts above BOQ</div>
                {bobAlerts.filter(a=>a.type==="Increase").length>0&&(
                  <div style={{display:"flex",flexDirection:"column",gap:3,maxHeight:72,overflowY:"auto",marginTop:8}}>
                    {bobAlerts.filter(a=>a.type==="Increase").slice(0,4).map((a,i)=>(
                      <div key={i} style={{fontSize:12,color:"#166534"}}>{a.acct} <span style={{fontWeight:600}}>{fk(a.boq)}→{fk(a.cur)}</span></div>
                    ))}
                    {bobAlerts.filter(a=>a.type==="Increase").length>4&&<div style={{fontSize:12,color:"#166534"}}>+{bobAlerts.filter(a=>a.type==="Increase").length-4} more</div>}
                  </div>
                )}
              </div>
              {/* Decreases — amber */}
              <div style={{padding:"12px 14px",background:"rgba(217,119,6,.06)",borderRadius:8,border:"0.5px solid rgba(217,119,6,.25)"}}>
                <div style={{fontSize:12,color:"#b45309",fontWeight:600,textTransform:"uppercase",marginBottom:6,letterSpacing:"0.04em"}}>↓ Account Decreases</div>
                <div style={{fontSize:22,fontWeight:700,color:"#b45309",marginBottom:2}}>{bobAlerts.filter(a=>a.type==="Decrease").length}</div>
                <div style={{fontSize:14,fontWeight:700,color:"#b45309",marginBottom:6}}>-{fk(totalDecreaseMrr)}</div>
                <div style={{fontSize:12,color:"#92400e"}}>accounts below BOQ</div>
                {bobAlerts.filter(a=>a.type==="Decrease").length>0&&(
                  <div style={{display:"flex",flexDirection:"column",gap:3,maxHeight:72,overflowY:"auto",marginTop:8}}>
                    {bobAlerts.filter(a=>a.type==="Decrease").slice(0,4).map((a,i)=>(
                      <div key={i} style={{fontSize:12,color:"#92400e"}}>{a.acct} <span style={{fontWeight:600}}>{fk(a.boq)}→{fk(a.cur)}</span></div>
                    ))}
                    {bobAlerts.filter(a=>a.type==="Decrease").length>4&&<div style={{fontSize:12,color:"#92400e"}}>+{bobAlerts.filter(a=>a.type==="Decrease").length-4} more</div>}
                  </div>
                )}
              </div>
              {/* Cancels — red */}
              <div style={{padding:"12px 14px",background:"rgba(220,38,38,.06)",borderRadius:8,border:"0.5px solid rgba(220,38,38,.25)"}}>
                <div style={{fontSize:12,color:"#b91c1c",fontWeight:600,textTransform:"uppercase",marginBottom:6,letterSpacing:"0.04em"}}>✕ Account Cancels</div>
                <div style={{fontSize:22,fontWeight:700,color:"#b91c1c",marginBottom:2}}>{bobAlerts.filter(a=>a.type==="Cancel").length}</div>
                <div style={{fontSize:14,fontWeight:700,color:"#b91c1c",marginBottom:6}}>-{fk(totalCancelMrr)}</div>
                <div style={{fontSize:12,color:"#991b1b"}}>accounts churned</div>
                {bobAlerts.filter(a=>a.type==="Cancel").length>0&&(
                  <div style={{display:"flex",flexDirection:"column",gap:3,maxHeight:72,overflowY:"auto",marginTop:8}}>
                    {bobAlerts.filter(a=>a.type==="Cancel").slice(0,4).map((a,i)=>(
                      <div key={i} style={{fontSize:12,color:"#991b1b"}}>{a.acct} <span style={{fontWeight:600}}>{fk(a.boq)}</span></div>
                    ))}
                    {bobAlerts.filter(a=>a.type==="Cancel").length>4&&<div style={{fontSize:12,color:"#991b1b"}}>+{bobAlerts.filter(a=>a.type==="Cancel").length-4} more</div>}
                  </div>
                )}
              </div>
            </div>
            {/* Revenue Recommendations — current quarter (no daily date available yet in source) */}
            {totalRevTot>0&&(
              <div style={{padding:"12px 14px",background:"rgba(255,80,0,.05)",borderRadius:8,border:"0.5px solid rgba(255,80,0,.2)"}}>
                <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:8}}>
                  <div style={{fontSize:12,color:"#c2410c",fontWeight:600,textTransform:"uppercase",letterSpacing:"0.04em"}}>💡 Revenue upgrades submitted by CSM — {curQLabel}</div>
                  <div style={{fontSize:14,fontWeight:700,color:"#FF5000"}}>+{fd(totalRevTot)}</div>
                </div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8}}>
                  <div style={{padding:"6px 10px",background:"rgba(255,80,0,.07)",borderRadius:6}}>
                    <div style={{fontSize:12,color:"#c2410c",marginBottom:2}}>MRR Added</div>
                    <div style={{fontSize:13,fontWeight:700,color:"#FF5000"}}>{fd(totalRevMrr)}</div>
                    <div style={{fontSize:12,color:"#9a3412"}}>{mrrSubs} sub{mrrSubs!==1?"s":""}</div>
                  </div>
                  <div style={{padding:"6px 10px",background:"rgba(255,80,0,.07)",borderRadius:6}}>
                    <div style={{fontSize:12,color:"#c2410c",marginBottom:2}}>One-Time</div>
                    <div style={{fontSize:13,fontWeight:700,color:"#FF5000"}}>{fd(totalRevOtr)}</div>
                    <div style={{fontSize:12,color:"#9a3412"}}>{otrSubs} sub{otrSubs!==1?"s":""}</div>
                  </div>
                  <div style={{padding:"6px 10px",background:"rgba(255,80,0,.07)",borderRadius:6}}>
                    <div style={{fontSize:12,color:"#c2410c",marginBottom:2}}>Non-Revenue</div>
                    <div style={{fontSize:13,fontWeight:700,color:"#FF5000"}}>{nonRevSubs}</div>
                    <div style={{fontSize:12,color:"#9a3412"}}>integrations</div>
                  </div>
                </div>
                <div style={{fontSize:12,color:"#9a3412",marginTop:6}}>Daily breakdown available once a submission date is added to the revenue form</div>
              </div>
            )}
          </>):<div style={{fontSize:12,color:"#808080",textAlign:"center",padding:"12px 0"}}>No Current Quarter BoB data loaded yet</div>}
        </div>

      {/* Account Coverage — book vs cadence vs onboarding */}
      <div style={{...card,marginBottom:16}}>
        <span style={lbl}>📦 Account Coverage</span>
        <div style={{fontSize:12,color:"#808080",marginBottom:14,marginTop:2}}>Book of business vs. accounts actively touched</div>
        {myCoverage.bobAccts>0 ? (
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr 1fr",gap:10}}>
            <div style={{padding:"10px 12px",background:"rgba(41,53,93,.04)",borderRadius:8}}>
              <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Book of Business</div>
              <div style={{fontSize:22,fontWeight:700,color:"#29355D"}}>{myCoverage.bobAccts}</div>
              <div style={{fontSize:12,color:"#aaa"}}>accounts assigned</div>
            </div>
            <div style={{padding:"10px 12px",background:"rgba(41,53,93,.04)",borderRadius:8}}>
              <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>In Cadence</div>
              <div style={{fontSize:22,fontWeight:700,color:"#6366f1"}}>{myCoverage.cadenceAccts}</div>
              <div style={{fontSize:12,color:"#aaa"}}>{myCoverage.bobAccts>0?Math.round(myCoverage.cadenceAccts/myCoverage.bobAccts*100)+"% of book":"unique accounts"}</div>
            </div>
            <div style={{padding:"10px 12px",background:"rgba(41,53,93,.04)",borderRadius:8}}>
              <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Open Onboarding</div>
              <div style={{fontSize:22,fontWeight:700,color:"#d97706"}}>{myCoverage.onboardingAccts}</div>
              <div style={{fontSize:12,color:"#aaa"}}>CER not yet completed</div>
            </div>
            <div style={{padding:"10px 12px",background:"rgba(22,163,74,.06)",borderRadius:8}}>
              <div style={{fontSize:12,color:"#166534",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Active</div>
              <div style={{fontSize:22,fontWeight:700,color:"#16a34a"}}>{myCoverage.activeAccts}</div>
              <div style={{fontSize:12,color:"#166534"}}>in cadence or CER</div>
            </div>
            <div style={{padding:"10px 12px",background:"rgba(100,116,139,.08)",borderRadius:8}}>
              <div style={{fontSize:12,color:"#475569",fontWeight:500,textTransform:"uppercase",marginBottom:3}}>Reactive</div>
              <div style={{fontSize:22,fontWeight:700,color:"#64748b"}}>{myCoverage.reactiveAccts}</div>
              <div style={{fontSize:12,color:"#64748b"}}>in neither</div>
            </div>
          </div>
        ) : <div style={{fontSize:12,color:"#808080",textAlign:"center",padding:"12px 0"}}>No coverage data loaded yet</div>}
      </div>

      {/* Cancel/decrease alerts */}
      {cancelAlerts.length>0&&(
        <div style={{...card,borderLeft:"4px solid #dc2626"}}>
          <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:10}}>
            <span style={{fontSize:16}}>🚨</span>
            <div>
              <span style={lbl}>Account Increases, Decreases, &amp; Cancels</span>
              <div style={{fontSize:12,color:"#aaa",marginTop:2,marginBottom:0}}>Change in MRR during current quarter</div>
            </div>
            <span id="alert-badge" style={{marginLeft:"auto",fontSize:13,fontWeight:600,padding:"2px 10px",borderRadius:20,
              background:alertFilter==="increase"?"rgba(22,163,74,.12)":alertFilter==="decrease"?"rgba(217,119,6,.12)":alertFilter==="cancel"?"rgba(220,38,38,.12)":"rgba(41,53,93,.06)",
              color:alertFilter==="increase"?"#15803d":alertFilter==="decrease"?"#b45309":alertFilter==="cancel"?"#991b1b":"#808080",
              border:"0.5px solid "+(alertFilter==="increase"?"rgba(22,163,74,.25)":alertFilter==="decrease"?"rgba(217,119,6,.25)":alertFilter==="cancel"?"rgba(220,38,38,.25)":"rgba(41,53,93,.15)")}}>
              {alertFilter==="increase"?cancelAlerts.filter(a=>a.type==="Increase").length:alertFilter==="decrease"?cancelAlerts.filter(a=>a.type==="Decrease").length:alertFilter==="cancel"?cancelAlerts.filter(a=>a.type==="Cancel"||a.type==="MC"||a.type==="BC"||a.type==="Alert").length:cancelAlerts.length} account{(alertFilter==="increase"?cancelAlerts.filter(a=>a.type==="Increase").length:alertFilter==="decrease"?cancelAlerts.filter(a=>a.type==="Decrease").length:alertFilter==="cancel"?cancelAlerts.filter(a=>a.type==="Cancel"||a.type==="MC"||a.type==="BC"||a.type==="Alert").length:cancelAlerts.length)!==1?"s":""}</span>
          </div>
          {(()=>{
            const filtered = alertFilter==="all" ? cancelAlerts :
              cancelAlerts.filter(a => {
                if (alertFilter==="increase") return a.type==="Increase";
                if (alertFilter==="decrease") return a.type==="Decrease";
                if (alertFilter==="cancel")   return a.type==="Cancel"||a.type==="MC"||a.type==="BC"||a.type==="Alert";
                return true;
              });
            return (<>
              <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
                {[["all","All"],["increase","Increases"],["decrease","Decreases"],["cancel","Cancels"]].map(([v,l])=>(
                  <button key={v} onClick={()=>setAlertFilter(v)}
                    style={{padding:"3px 12px",borderRadius:20,border:"0.5px solid "+(
                      v==="increase"?"rgba(22,163,74,.4)":v==="decrease"?"rgba(217,119,6,.4)":v==="cancel"?"rgba(220,38,38,.4)":"rgba(41,53,93,.2)"
                    ),background:alertFilter===v?(
                      v==="increase"?"rgba(22,163,74,.12)":v==="decrease"?"rgba(217,119,6,.12)":v==="cancel"?"rgba(220,38,38,.12)":"#29355D"
                    ):"#fff",
                    color:alertFilter===v?(
                      v==="increase"?"#15803d":v==="decrease"?"#b45309":v==="cancel"?"#991b1b":"#fff"
                    ):(v==="increase"?"#15803d":v==="decrease"?"#b45309":v==="cancel"?"#991b1b":"#808080"),
                    fontSize:13,fontWeight:alertFilter===v?600:400,cursor:"pointer"}}>
                    {l}
                  </button>
                ))}
              </div>
              <div style={{display:"flex",flexDirection:"column",gap:8}}>
                {filtered.slice(0,30).map((a,i)=>{
                  const isInc = a.type==="Increase";
                  const isDec = a.type==="Decrease";
                  const bg    = isInc?"rgba(22,163,74,.06)":isDec?"rgba(217,119,6,.06)":"rgba(220,38,38,.06)";
                  const bdr   = isInc?"rgba(22,163,74,.25)":isDec?"rgba(217,119,6,.25)":"rgba(220,38,38,.2)";
                  const badgeBg  = isInc?"rgba(22,163,74,.12)":isDec?"rgba(217,119,6,.12)":"rgba(220,38,38,.12)";
                  const badgeCol = isInc?"#15803d":isDec?"#b45309":"#991b1b";
                  return (
                    <div key={i} style={{display:"flex",alignItems:"center",gap:12,padding:"10px 14px",background:bg,borderRadius:8,border:"0.5px solid "+bdr}}>
                      <div style={{flex:1}}>
                        <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{a.acct||"Unknown account"}</div>
                        <div style={{fontSize:13,color:"#808080",marginTop:2}}>{!filterCSM&&`${dispName(a.csm)} · `}{a.boq!=null&&`BOQ: ${fk(a.boq)}`}{a.cur!=null&&a.cur>0&&` → ${fk(a.cur)}`}{a.mrr&&`${fk(a.mrr)}/mo`}</div>
                      </div>
                      <span style={{fontSize:12,fontWeight:600,padding:"2px 8px",borderRadius:20,background:badgeBg,color:badgeCol}}>{a.type}</span>
                    </div>
                  );
                })}
                {filtered.length>30&&<div style={{fontSize:13,color:"#808080",textAlign:"center"}}>+{filtered.length-30} more</div>}
                {filtered.length===0&&<div style={{fontSize:12,color:"#808080",textAlign:"center",padding:"8px 0"}}>No {alertFilter} accounts</div>}
              </div>
            </>);
          })()}
        </div>
      )}

      {/* Today by CSM */}
      {!filterCSM&&csmFiltered.length>0&&(
        <div style={card}>
          <span style={lbl}>📋 Activity by CSM — {dashLabel}</span>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>{[["CSM","left","#808080"],["Scheduled","right","#5378FC"],["Completed","right","#16a34a"],["No Shows","right","#dc2626"],["Cancelled","right","#d97706"]].map(([h,a,c])=>(<th key={h} style={{padding:"0 8px 8px 0",textAlign:a,fontSize:12,textTransform:"uppercase",color:c,fontWeight:500,borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>{h}</th>))}</tr></thead>
            <tbody>{csmFiltered.map(r=>(<tr key={r.name}>
              <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",fontWeight:500,color:"#29355D"}}>{dispName(r.name)}</td>
              <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:r.scheduled>0?"#5378FC":"#ccc",fontWeight:r.scheduled>0?600:400}}>{r.scheduled||"—"}</td>
              <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:r.completed>0?"#16a34a":"#ccc",fontWeight:r.completed>0?600:400}}>{r.completed||"—"}</td>
              <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:r.noShow>0?"#dc2626":"#ccc"}}>{r.noShow||"—"}</td>
              <td style={{padding:"8px 8px 8px 0",borderBottom:"0.5px solid rgba(41,53,93,.05)",textAlign:"right",color:r.cancelled>0?"#d97706":"#ccc"}}>{r.cancelled||"—"}</td>
            </tr>))}</tbody>
          </table>
        </div>
      )}
    </div>
  );
}
// ═══════════════════════════════════════════════════════════════════════════


// ═══════════════════════════════════════════════════════════════════════════
// CER VIEW — Client Engagement Roadmaps tab
// ═══════════════════════════════════════════════════════════════════════════
// CER sheets are pasted from Salesforce exports, and column headers / name formats drift between pulls
// (stray spaces, renamed columns, "Last, First" instead of "First Last"). Give every row the canonical column
// names the CER screens read, and a canonical owner name, so a small export change can't silently zero the tab.
function normalizeCerRow(r) {
  const clean = k => String(k).replace(/\u00a0/g," ").trim().toLowerCase();
  const keys = Object.keys(r||{});
  const out = {...r};
  const fill = (canon, ...res) => {
    if (out[canon] !== undefined && String(out[canon]).trim() !== "") return;
    for (const re of res) { const k = keys.find(k=>re.test(clean(k))); if (k!==undefined && String(r[k]).trim()!=="") { out[canon] = r[k]; return; } }
  };
  fill("Form Start Date", /^form start date$/, /form start/, /^start date$/);
  fill("Form End Date",   /^form end date$/,   /form end/,   /^end date$/);
  fill("Client Engagement Roadmap: Owner Name", /^client engagement roadmap: owner name$/, /owner name/, /onboarding form owner/, /roadmap owner/);
  fill("Status", /^status$/, /status/);
  fill("CSM Coach Name", /csm coach/, /coach/);
  const o = String(out["Client Engagement Roadmap: Owner Name"]||"").trim();
  if (o) out["Client Engagement Roadmap: Owner Name"] = normalizeSFCsmName(o);
  return out;
}

function CERView({cerAssigned=[], filterCoach="", filterCSM="", csms=[]}) {
  const [cerDateFilter, setCerDateFilter] = React.useState("quarter");
  const [cerStatusFilter, setCerStatusFilter] = React.useState("all");
  const [cerSort, setCerSort] = React.useState({col:"assigned", dir:"desc"});
  const [cerExpanded, setCerExpanded] = React.useState(null);
  const [cerAcctSort, setCerAcctSort] = React.useState({col:"date", dir:"desc"});

  const now = new Date();

  // ── Date boundaries ──
  const thisMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const thisMonthEnd   = new Date(now.getFullYear(), now.getMonth()+1, 0, 23, 59, 59);
  const thisQtrM       = Math.floor(now.getMonth()/3)*3;
  const thisQtrStart   = new Date(now.getFullYear(), thisQtrM, 1);
  const thisQtrEnd     = new Date(now.getFullYear(), thisQtrM+3, 0, 23, 59, 59);
  const thisYearStart  = new Date(now.getFullYear(), 0, 1);
  const thisYearEnd    = new Date(now.getFullYear(), 11, 31, 23, 59, 59);

  const dateRange = cerDateFilter==="month"  ? [thisMonthStart, thisMonthEnd]
                  : cerDateFilter==="quarter" ? [thisQtrStart,   thisQtrEnd]
                  :                             [thisYearStart,  thisYearEnd];

  const dateLabel = cerDateFilter==="month"
    ? now.toLocaleDateString("en-US",{month:"long",year:"numeric"})
    : cerDateFilter==="quarter"
      ? `Q${Math.floor(now.getMonth()/3)+1} ${now.getFullYear()} (${thisQtrStart.toLocaleDateString("en-US",{month:"short",day:"numeric"})} – ${thisQtrEnd.toLocaleDateString("en-US",{month:"short",day:"numeric"})})`
      : `${now.getFullYear()}`;

  const parseD = s => {
    if(!s) return null;
    const d = new Date(s); if(!isNaN(d)) return d;
    const sr = toSerial(s); const x = sr==null ? null : xlSerialToDate(sr);   // "10/7/26 10:49" style fallbacks
    return x ? new Date(x.getUTCFullYear(),x.getUTCMonth(),x.getUTCDate(),x.getUTCHours(),x.getUTCMinutes()) : null;
  };
  const inRange = d => d && d>=dateRange[0] && d<=dateRange[1];

  // ── Filter rows by date (Form Start Date) + coach/CSM ──
  // Two paths, matching MyDashboard's filterCER exactly: try the CSM owner
  // name first (via ROSTER), then fall back to whatever coach name is
  // literally on the CER row itself. A row whose owner name doesn't resolve
  // cleanly (spelling variant not yet in NAME_NORM) can still match this way
  // — this is exactly what was silently failing for Newell Godwin's team.
  const lk2 = n => { const nn=norm(n); return ROSTER[nn]||null; };
  const normCoach = n => String(n||"").replace(/\s/g,"").toLowerCase();
  const csmNameSet = new Set(csms.map(c=>norm(c.name)));
  const coachKeys = filterCoach ? new Set([normCoach(COACHES.find(c=>c.e===filterCoach)?.n||"")]) : null;
  const filteredRows = cerAssigned.filter(r => {
    const d = parseD(r["Form Start Date"]);
    if (!inRange(d)) return false;
    const owner = String(r["Client Engagement Roadmap: Owner Name"]||"").trim();
    if (filterCSM) return norm(owner)===norm(filterCSM);
    if (filterCoach) {
      const info = lk2(owner);
      if (info && info.c === filterCoach) return true;
      if (csmNameSet.has(norm(owner))) return true;
      const coach = normCoach(r["CSM Coach Name"]||r["Coach"]||"");
      return !!(coachKeys && coachKeys.has(coach));
    }
    return isValidCSM(owner);
  });

  // Status helper
  const getStatus = r => {
    const s = String(r["Status"]||"").trim();
    if (s==="Completed") return "completed";
    if (s==="In Progress") return "inprogress";
    return "new";
  };

  // Apply status filter
  const visibleRows = cerStatusFilter==="all" ? filteredRows
    : filteredRows.filter(r => getStatus(r)===cerStatusFilter);

  // ── Summary counts from filteredRows (not status-filtered) ──
  const totalAssigned   = filteredRows.length;
  const totalCompleted  = filteredRows.filter(r=>getStatus(r)==="completed").length;
  const totalInProgress = filteredRows.filter(r=>getStatus(r)==="inprogress").length;
  const totalNew        = filteredRows.filter(r=>getStatus(r)==="new").length;

  // ── Group by CSM ──
  const byCSM = {};
  visibleRows.forEach(r => {
    const csm = String(r["Client Engagement Roadmap: Owner Name"]||"").trim();
    if (!byCSM[csm]) byCSM[csm] = {name:csm, rows:[], assigned:0, completed:0, inprogress:0, newCount:0};
    byCSM[csm].rows.push(r);
    byCSM[csm].assigned++;
    const s = getStatus(r);
    if (s==="completed")  byCSM[csm].completed++;
    if (s==="inprogress") byCSM[csm].inprogress++;
    if (s==="new")        byCSM[csm].newCount++;
  });

  // ── Sort CSM rows ──
  const csmRows = Object.values(byCSM).sort((a,b) => {
    const dir = cerSort.dir==="asc" ? 1 : -1;
    if (cerSort.col==="csm")        return dir*(a.name.localeCompare(b.name));
    if (cerSort.col==="assigned")   return dir*(a.assigned-b.assigned);
    if (cerSort.col==="completed")  return dir*(a.completed-b.completed);
    if (cerSort.col==="inprogress") return dir*(a.inprogress-b.inprogress);
    if (cerSort.col==="new")        return dir*(a.newCount-b.newCount);
    return 0;
  });

  const sortCol = (col) => {
    setCerSort(s => s.col===col ? {col, dir:s.dir==="asc"?"desc":"asc"} : {col, dir:"desc"});
  };

  const sortIcon = col => cerSort.col===col ? (cerSort.dir==="desc"?"↓":"↑") : "↕";

  // ── Sort account rows ──
  const sortAccts = (rows) => [...rows].sort((a,b) => {
    const dir = cerAcctSort.dir==="asc" ? 1 : -1;
    if (cerAcctSort.col==="date") {
      const da = parseD(a["Form Start Date"])||new Date(0);
      const db = parseD(b["Form Start Date"])||new Date(0);
      return dir*(da-db);
    }
    if (cerAcctSort.col==="acct") return dir*(String(a["Account"]||"").localeCompare(String(b["Account"]||"")));
    if (cerAcctSort.col==="status") return dir*(getStatus(a).localeCompare(getStatus(b)));
    return 0;
  });

  const sortAcct = col => setCerAcctSort(s => s.col===col ? {col, dir:s.dir==="asc"?"desc":"asc"} : {col, dir:"desc"});
  const sortAcctIcon = col => cerAcctSort.col===col ? (cerAcctSort.dir==="desc"?"↓":"↑") : "↕";

  const fmtDate = s => {
    const d = parseD(s); if(!d) return "—";
    return d.toLocaleDateString("en-US",{month:"short",day:"numeric",year:"numeric"});
  };

  const statusPill = s => {
    if (s==="completed")  return <span style={{fontSize:12,padding:"2px 8px",borderRadius:20,background:"rgba(22,163,74,.08)",color:"#15803d",border:"0.5px solid rgba(22,163,74,.2)",fontWeight:500}}>Completed</span>;
    if (s==="inprogress") return <span style={{fontSize:12,padding:"2px 8px",borderRadius:20,background:"rgba(217,119,6,.08)",color:"#b45309",border:"0.5px solid rgba(217,119,6,.2)",fontWeight:500}}>In progress</span>;
    return <span style={{fontSize:12,padding:"2px 8px",borderRadius:20,background:"rgba(41,53,93,.06)",color:"#808080",border:"0.5px solid rgba(41,53,93,.15)",fontWeight:500}}>New</span>;
  };

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:16},
    th:{padding:"9px 12px",textAlign:"left",fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.05em",borderBottom:"0.5px solid rgba(41,53,93,.08)",cursor:"pointer",whiteSpace:"nowrap",userSelect:"none"},
    td:{padding:"10px 12px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D"},
  };

  // ── Export CSV ──
  const exportCSV = () => {
    const rows = [["CSM","Account","Form Start Date","Status"]];
    csmRows.forEach(g => sortAccts(g.rows).forEach(r => {
      rows.push([g.name, r["Account"]||"", fmtDate(r["Form Start Date"]), r["Status"]||""]);
    }));
    const csv = rows.map(r=>r.map(c=>`"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    const a = document.createElement("a");
    a.href = "data:text/csv;charset=utf-8,"+encodeURIComponent(csvContent);
    a.download = `CERs_${dateLabel.replace(/\s/g,"_")}.csv`;
    a.click();
  };

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>

      {/* Header */}
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:18,fontWeight:600,color:"#29355D"}}>📋 Client Engagement Roadmaps</div>
          <div style={{fontSize:12,color:"#808080",marginTop:2}}>{dateLabel} · {totalAssigned} assigned</div>
        </div>
        <button onClick={exportCSV} style={{fontSize:12,padding:"6px 14px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#29355D",cursor:"pointer",fontWeight:500}}>↓ Export CSV</button>
      </div>

      {/* Summary tiles */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,minmax(0,1fr))",gap:10,marginBottom:16}}>
        {[
          {l:"Assigned",   v:totalAssigned,   col:"#29355D", sub:"form start date"},
          {l:"Completed",  v:totalCompleted,  col:"#16a34a", sub:"status completed"},
          {l:"In progress",v:totalInProgress, col:"#d97706", sub:"open + on hold"},
          {l:"New",        v:totalNew,        col:"#808080", sub:"not yet started"},
        ].map(t=>(
          <div key={t.l} style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderTop:"3px solid "+t.col,borderRadius:12,padding:"12px 16px",boxShadow:"0 1px 4px rgba(41,53,93,.05)"}}>
            <div style={{fontSize:12,color:"#808080",textTransform:"uppercase",fontWeight:500,marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:24,fontWeight:700,color:t.col,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:12,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      {/* Date + status filters */}
      <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap",alignItems:"center"}}>
        {[["month","This month"],["quarter","This quarter"],["year","This year"]].map(([v,l])=>(
          <button key={v} onClick={()=>setCerDateFilter(v)}
            style={{padding:"4px 14px",borderRadius:20,border:"0.5px solid "+(cerDateFilter===v?"#29355D":"rgba(41,53,93,.2)"),
              background:cerDateFilter===v?"#29355D":"#fff",color:cerDateFilter===v?"#fff":"#808080",
              fontSize:12,fontWeight:cerDateFilter===v?500:400,cursor:"pointer"}}>
            {l}
          </button>
        ))}
        <div style={{width:1,height:20,background:"rgba(41,53,93,.15)",margin:"0 4px"}}/>
        {[["all","All"],["completed","Completed"],["inprogress","In progress"],["new","New"]].map(([v,l])=>(
          <button key={v} onClick={()=>setCerStatusFilter(v)}
            style={{padding:"4px 12px",borderRadius:20,cursor:"pointer",fontSize:12,fontWeight:cerStatusFilter===v?500:400,
              border:"0.5px solid "+(v==="completed"?"rgba(22,163,74,.35)":v==="inprogress"?"rgba(217,119,6,.35)":v==="new"?"rgba(41,53,93,.2)":"rgba(41,53,93,.25)"),
              background:cerStatusFilter===v?(v==="completed"?"rgba(22,163,74,.1)":v==="inprogress"?"rgba(217,119,6,.1)":v==="new"?"rgba(41,53,93,.08)":"#29355D"):"#fff",
              color:cerStatusFilter===v?(v==="completed"?"#15803d":v==="inprogress"?"#b45309":v==="new"?"#29355D":"#fff"):(v==="completed"?"#15803d":v==="inprogress"?"#b45309":"#808080")}}>
            {l}
          </button>
        ))}
      </div>

      {/* Table */}
      {csmRows.length===0 ? (
        <div style={{...S.card,textAlign:"center",padding:"40px 24px",color:"#808080"}}>
          <div style={{fontSize:28,marginBottom:10}}>📋</div>
          <div style={{fontSize:14,fontWeight:600,color:"#29355D",marginBottom:6}}>No CER data for this period</div>
          <div style={{fontSize:12}}>Try a different date range or check that the Google Sheet is published</div>
          {(() => {
            const withDate = cerAssigned.filter(r=>parseD(r["Form Start Date"]));
            const inRng = withDate.filter(r=>inRange(parseD(r["Form Start Date"])));
            const known = inRng.filter(r=>isValidCSM(String(r["Client Engagement Roadmap: Owner Name"]||"").trim()));
            return (
              <div style={{fontSize:11,color:"#808080",marginTop:14,lineHeight:1.6,textAlign:"left",maxWidth:620,marginLeft:"auto",marginRight:"auto",background:"rgba(41,53,93,.04)",borderRadius:8,padding:"8px 12px"}}>
                <b>Diagnostics</b> · rows loaded from the CER Assigned sheet: {cerAssigned.length}
                {cerAssigned.length===0
                  ? " — the sheet came back empty (not published to the web, or the request failed)."
                  : <> · with a readable Form Start Date: {withDate.length} · in this date range: {inRng.length} · owner is a CSM on the roster: {known.length}
                      <br/>Columns found: {Object.keys(cerAssigned[0]).join(" | ")}
                      {withDate.length>0 && <><br/>Example Form Start Date: {String(cerAssigned.find(r=>parseD(r["Form Start Date"]))["Form Start Date"])} · example owner: {String(cerAssigned[0]["Client Engagement Roadmap: Owner Name"]||"(blank)")}</>}
                    </>}
              </div>
            );
          })()}
        </div>
      ) : (
        <div style={{background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden",boxShadow:"0 1px 4px rgba(41,53,93,.05)"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr>
                <th style={{...S.th,width:28}}></th>
                <th style={S.th} onClick={()=>sortCol("csm")}>CSM <span style={{fontSize:9,opacity:.6}}>{sortIcon("csm")}</span></th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>sortCol("assigned")}>Assigned <span style={{fontSize:9,opacity:.6}}>{sortIcon("assigned")}</span></th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>sortCol("completed")}>Completed <span style={{fontSize:9,opacity:.6}}>{sortIcon("completed")}</span></th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>sortCol("inprogress")}>In progress <span style={{fontSize:9,opacity:.6}}>{sortIcon("inprogress")}</span></th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>sortCol("new")}>New <span style={{fontSize:9,opacity:.6}}>{sortIcon("new")}</span></th>
              </tr>
            </thead>
            <tbody>
              {csmRows.map(g => {
                const isExp = cerExpanded===g.name;
                const acctRows = sortAccts(g.rows);
                return (
                  <React.Fragment key={g.name}>
                    <tr onClick={()=>setCerExpanded(isExp?null:g.name)}
                      style={{cursor:"pointer",background:isExp?"rgba(41,53,93,.03)":"#fff",transition:"background .1s"}}>
                      <td style={{...S.td,color:"#808080",fontSize:13,paddingLeft:14}}>{isExp?"▼":"▶"}</td>
                      <td style={{...S.td,fontWeight:600,color:"#29355D"}}>{dispName(g.name)}</td>
                      <td style={{...S.td,textAlign:"right"}}>{g.assigned}</td>
                      <td style={{...S.td,textAlign:"right",color:"#16a34a",fontWeight:g.completed>0?600:400}}>{g.completed||"—"}</td>
                      <td style={{...S.td,textAlign:"right",color:g.inprogress>0?"#d97706":"#ccc"}}>{g.inprogress||"—"}</td>
                      <td style={{...S.td,textAlign:"right",color:"#808080"}}>{g.newCount||"—"}</td>
                    </tr>
                    {isExp&&(
                      <tr>
                        <td colSpan={6} style={{padding:0,background:"rgba(41,53,93,.02)"}}>
                          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                            <thead>
                              <tr style={{borderBottom:"0.5px solid rgba(41,53,93,.08)"}}>
                                <th style={{...S.th,paddingLeft:44,fontSize:9}} onClick={()=>sortAcct("acct")}>Account <span style={{fontSize:8,opacity:.6}}>{sortAcctIcon("acct")}</span></th>
                                <th style={{...S.th,fontSize:9}} onClick={()=>sortAcct("date")}>Form start date <span style={{fontSize:8,opacity:.6}}>{sortAcctIcon("date")}</span></th>
                                <th style={{...S.th,fontSize:9}} onClick={()=>sortAcct("status")}>Status <span style={{fontSize:8,opacity:.6}}>{sortAcctIcon("status")}</span></th>
                              </tr>
                            </thead>
                            <tbody>
                              {acctRows.map((r,i)=>(
                                <tr key={i} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                                  <td style={{padding:"7px 12px 7px 44px",color:"#29355D"}}>{r["Account"]||"—"}</td>
                                  <td style={{padding:"7px 12px",color:"#808080"}}>{fmtDate(r["Form Start Date"])}</td>
                                  <td style={{padding:"7px 12px"}}>{statusPill(getStatus(r))}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
// ═══════════════════════════════════════════════════════════════════════════


// ═══════════════════════════════════════════════════════════════════════════
// CAPACITY VIEW — master PIN only, hidden from coaches and CSMs
// ═══════════════════════════════════════════════════════════════════════════
function CapacityView({csms=[], callData={}, callRaw=[], cadenceFull=[], domoBoq=[], filterCoach="", filterCSM=""}) {
  const [capPeriod, setCapPeriod] = React.useState("today"); // today | week | month | quarter

  const now = filterCSM ? getNowForCsm(filterCSM) : new Date();
  const startOfDay = d => { const x = new Date(d); x.setHours(0,0,0,0); return x; };
  const todayStart = startOfDay(now);

  // ── Real period boundaries (local time) ──────────────────────────────────
  const dow = todayStart.getDay(); // 0=Sun..6=Sat
  const mondayOffset = dow===0 ? 6 : dow-1;
  const weekStart = new Date(todayStart); weekStart.setDate(weekStart.getDate()-mondayOffset);
  const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const qStartMonth = Math.floor(now.getMonth()/3)*3;
  const quarterStart = new Date(now.getFullYear(), qStartMonth, 1);

  const PERIODS = {
    today:   {label:"Today",           start: todayStart},
    week:    {label:"This week (WTD)", start: weekStart},
    month:   {label:"Month to date",   start: monthStart},
    quarter: {label:"Quarter to date", start: quarterStart},
  };
  const period = PERIODS[capPeriod];

  // Working days elapsed in the period so far (Mon–Fri, inclusive of today) —
  // this is what "average per day" divides by, so it's a real trailing average,
  // not a forward-looking projection.
  const workDaysElapsed = (start) => {
    let n = 0;
    const d = new Date(start);
    while (d <= todayStart) {
      const wd = d.getDay();
      if (wd!==0 && wd!==6) n++;
      d.setDate(d.getDate()+1);
    }
    return Math.max(1, n);
  };
  const elapsedDays = workDaysElapsed(period.start);

  // Daily targets — always expressed per working day, regardless of which
  // period is selected, so "avg/day" is apples-to-apples across Today/WTD/MTD/QTD.
  const dailyCallTarget = [3,4];
  const dailyCadTarget  = [4,6];
  const dailyCombTarget = [7,10];

  const parseDate = s => { const d = new Date(s); return isNaN(d) ? null : d; };
  const inPeriod  = (date, start) => date >= start && date <= now;

  // ── BoB accounts per CSM (unchanged — from domoBoq) ───────────────────────
  const lfSwap = n => { if(!n)return n; const p=n.split(","); return p.length===2?p[1].trim()+" "+p[0].trim():n; };
  const bobByCsm = {}; // normName -> Set of EIDs
  domoBoq.forEach(r => {
    const csmRaw = String(r["CSM Name"]||"").trim();
    if (!csmRaw || /TOTAL|GRAND/i.test(csmRaw) || /\bTOTAL$/i.test(csmRaw)) return;
    const eid  = String(r["Enterprise ID"]||r["Enterprise Id"]||"").trim().toUpperCase();
    if (!eid || /count/i.test(eid)) return;
    const csmNorm = norm(lfSwap(csmRaw)) || lfSwap(csmRaw);
    if (!bobByCsm[csmNorm]) bobByCsm[csmNorm] = new Set();
    bobByCsm[csmNorm].add(eid);
  });

  // ── Cadence: true active-cadence accounts + a dated activity log ─────────
  // openAcctByCsm   = unique accounts per CSM with >=1 Open touchpoint (the
  //                   real "active cadence" count — no BoB name-matching).
  // cadActivityByCsm = dated log of Completed/Open touchpoints (work actually
  //                    completed or currently assigned), used for period averages.
  const openAcctByCsm = {};
  const cadActivityByCsm = {};
  cadenceFull.forEach(r => {
    const assigned = String(r["Cadence Member: Assigned"]||"").trim();
    const acct     = String(r["Cadence Member: Account"]||"").trim();
    const status   = String(r["Status"]||"").trim();
    if (!assigned || !acct) return;
    const csmNorm = norm(assigned) || assigned;
    if (!openAcctByCsm[csmNorm]) { openAcctByCsm[csmNorm] = new Set(); cadActivityByCsm[csmNorm] = []; }
    const acctKey = acct.toLowerCase().trim();
    if (status === "Open") openAcctByCsm[csmNorm].add(acctKey);
    // "Work completed or assigned" = Completed (done) or Open (currently due) —
    // Skipped/Removed rows are neither, so they're excluded from the activity log.
    if (status === "Completed" || status === "Open") {
      const due = parseDate(r["Due Date/Time"]);
      if (due) cadActivityByCsm[csmNorm].push({date: due});
    }
  });

  // ── Onboarding: unique client accounts per CSM per month, by email ────────
  // This pass is intentionally separate from call-volume counting below — it
  // NEEDS an email to identify a distinct client, so rows without one are
  // correctly excluded here (they simply can't be attributed to an account).
  const callAcctsByCsm = {}; // normName -> {monthKey (YYYY-MM) -> Set of client emails that month}
  const seenBooking = new Set(); // same booking re-uploaded (Scheduled -> Completed) shouldn't double count
  callRaw.forEach(r => {
    const apptTime = String(r["Appointment Time"] || r["appointment_time"] || "").trim();
    const staffRaw = String(r["Staff Name"] || r["Staff"] || r["csm_name"] || r["Assigned To"] || "").trim();
    const svcRaw   = String(r["Service Name"] || r["Service"] || r["service_type"] || r["Appointment Type"] || "").trim();
    const emailRaw = String(r["Client Email"] || r["email"] || "").trim().toLowerCase();
    if (!staffRaw || !apptTime || !emailRaw) return;
    const csm = norm(staffRaw) || staffRaw;
    const apptStatus = String(r["Appointment Status"] || r["Status"] || r["status"] || "").toLowerCase().trim();
    let statusKey = null;
    if      (apptStatus.includes("complet"))                                                             statusKey = "completed";
    else if (apptStatus.includes("no show") || apptStatus.includes("noshow") || apptStatus.includes("no-show")) statusKey = "no show";
    else if (apptStatus.includes("cancel"))                                                              statusKey = "cancelled";
    else if (apptStatus.includes("schedul") || apptStatus.includes("created"))                          statusKey = "scheduled";
    if (!statusKey || statusKey === "cancelled") return; // a cancelled call didn't work the account

    const apptDate = parseDate(apptTime);
    if (!apptDate) return;
    // A booking still marked Scheduled after its time has passed was rescheduled — it didn't work the account yet.
    // (Checked before the duplicate check so a stale Scheduled row can't shadow the Completed row for the same booking.)
    if (statusKey === "scheduled" && apptDate.getTime() < Date.now()) return;

    const dedupKey = [apptTime, emailRaw, svcRaw].join("|");
    if (seenBooking.has(dedupKey)) return;
    seenBooking.add(dedupKey);
    const monthKey = apptDate.getFullYear() + "-" + String(apptDate.getMonth()+1).padStart(2,"0");

    if (!callAcctsByCsm[csm]) callAcctsByCsm[csm] = {};
    if (!callAcctsByCsm[csm][monthKey]) callAcctsByCsm[csm][monthKey] = new Set();
    callAcctsByCsm[csm][monthKey].add(emailRaw);
  });

  // ── Call volume per day, per CSM — built from `callData`, the SAME
  //    already-deduped aggregation the Calls page itself displays (handles
  //    pre-aggregated legacy rows and doesn't require an email on every row,
  //    unlike the email-keyed onboarding pass above). This is what "calls
  //    today / this week / etc." should match against the Calls tab. ──────
  const callVolByCsmDay = {}; // normName -> {dayKey -> count}  (completed+scheduled+noShow, excludes cancelled)
  Object.entries(callData).forEach(([csm, days]) => {
    callVolByCsmDay[csm] = {};
    Object.entries(days).forEach(([dayKey, svcs]) => {
      let n = 0;
      Object.values(svcs).forEach(s => { n += (s.completed||0) + (s.scheduled||0) + (s.noShow||0); });
      callVolByCsmDay[csm][dayKey] = n;
    });
  });

  // ── Resolve a canonical (roster) name to whichever key a data source used ──
  const resolveKey = (canonicalNorm, map) => {
    if (map[canonicalNorm]) return canonicalNorm;
    const canonical = Object.values(NAME_NORM).find(v => norm(v) === canonicalNorm);
    if (canonical) {
      const aliasKey = Object.keys(NAME_NORM).find(k => NAME_NORM[k] === canonical && map[k]);
      if (aliasKey) return aliasKey;
    }
    return canonicalNorm;
  };

  // ── Per-CSM stats ─────────────────────────────────────────────────────────
  const csmRows = csms.map(c => {
    const csmNorm = norm(c.name);

    const bobKey = resolveKey(csmNorm, bobByCsm);
    const totalAccts = (bobByCsm[bobKey] || new Set()).size;

    const cadKey = resolveKey(csmNorm, openAcctByCsm);
    const activeCount = (openAcctByCsm[cadKey] || new Set()).size; // true active-cadence count

    const callKey = resolveKey(csmNorm, callVolByCsmDay);

    // Onboarding = AVERAGE unique clients called per month, by email — not a
    // lifetime cumulative count. A cumulative count picks up years of call
    // history (former clients, reassigned accounts, one-off outreach) and
    // balloons far past the current book size. Averaging per calendar month
    // gives a steady-state "how many distinct clients does this CSM typically
    // call in a month" figure instead.
    const onbKey = resolveKey(csmNorm, callAcctsByCsm);
    const monthlyClientSets = Object.values(callAcctsByCsm[onbKey] || {});
    const onboardingCount = monthlyClientSets.length
      ? monthlyClientSets.reduce((s,set)=>s+set.size,0) / monthlyClientSets.length
      : 0;
    const onboardingMonths = monthlyClientSets.length;

    // "Actively working" = cadence accounts + call accounts. This is a simple
    // sum, not a de-duplicated union — cadence is keyed by company name and
    // calls by client email, and there's no shared key today to reconcile
    // overlap between the two sources. Cross-referenced against total book size.
    const workingCount = activeCount + onboardingCount;
    const workingPct = totalAccts > 0 ? workingCount / totalAccts : null;

    // ── Real, period-based averages (not a forward projection) ─────────────
    const cadInPeriod  = (cadActivityByCsm[cadKey] || []).filter(a => inPeriod(a.date, period.start)).length;
    const callInPeriod = Object.entries(callVolByCsmDay[callKey] || {})
      .filter(([dayKey]) => {
        const [y,m,d] = dayKey.split("-").map(Number);
        return inPeriod(new Date(y, m-1, d), period.start); // local-time construction — a bare "YYYY-MM-DD" string parses as UTC and can land on the wrong local day
      })
      .reduce((s,[,n]) => s+n, 0);
    const callsPerDay = callInPeriod / elapsedDays;
    const cadPerDay   = cadInPeriod  / elapsedDays;
    const combined    = callsPerDay + cadPerDay;

    const getStatus = (val, [lo,hi]) => val>=lo&&val<=hi?"on":val<lo?"under":"over";

    return {
      c, name: c.name, totalAccts, activeCount, onboardingCount, onboardingMonths, workingCount, workingPct,
      cadInPeriod, callInPeriod, callsPerDay, cadPerDay, combined,
      callStatus:    getStatus(callsPerDay, dailyCallTarget),
      cadStatus:     getStatus(cadPerDay,   dailyCadTarget),
      overallStatus: getStatus(combined,    dailyCombTarget),
    };
  }).filter(r => r.totalAccts > 0 || r.activeCount > 0 || r.onboardingCount > 0 || r.callInPeriod > 0)
    .sort((a,b) => b.totalAccts - a.totalAccts);

  // ── Org totals ─────────────────────────────────────────────────────────────
  const orgAccts    = csmRows.reduce((s,r)=>s+r.totalAccts,0);
  const orgActive   = csmRows.reduce((s,r)=>s+r.activeCount,0);
  const orgOnb      = csmRows.reduce((s,r)=>s+r.onboardingCount,0);
  const orgWorking  = csmRows.reduce((s,r)=>s+r.workingCount,0);
  const avgCalls    = csmRows.length ? csmRows.reduce((s,r)=>s+r.callsPerDay,0)/csmRows.length : 0;
  const avgCad      = csmRows.length ? csmRows.reduce((s,r)=>s+r.cadPerDay,0)/csmRows.length : 0;

  const statusPill = s => {
    const col = s==="on"?"#16a34a":s==="under"?"#d97706":"#dc2626";
    const bg  = s==="on"?"rgba(22,163,74,.1)":s==="under"?"rgba(217,119,6,.1)":"rgba(220,38,38,.1)";
    const lbl = s==="on"?"On track":s==="under"?"Under":"Over";
    return <span style={{fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:20,background:bg,color:col}}>{lbl}</span>;
  };

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
  };

  const fmt1 = n => Number(n||0).toFixed(1);

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      {/* Header */}
      <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:2}}>⚡ Capacity Model</div>
          <div style={{fontSize:13,color:"#808080"}}>Master view only · {period.label} · {elapsedDays} working day{elapsedDays===1?"":"s"} elapsed</div>
        </div>
        <div style={{display:"flex",gap:6}}>
          {[["today","Today"],["week","Week"],["month","MTD"],["quarter","QTD"]].map(([v,l])=>(
            <button key={v} onClick={()=>setCapPeriod(v)}
              style={{padding:"4px 14px",borderRadius:20,fontSize:13,fontWeight:500,cursor:"pointer",
                border:"0.5px solid "+(capPeriod===v?"#29355D":"rgba(41,53,93,.2)"),
                background:capPeriod===v?"#29355D":"#fff",color:capPeriod===v?"#fff":"#808080"}}>
              {l}
            </button>
          ))}
        </div>
      </div>

      {/* Targets — always per working day, so they're comparable across periods */}
      <div style={{display:"flex",gap:6,alignItems:"center",marginBottom:14,flexWrap:"wrap"}}>
        <span style={{fontSize:12,color:"#808080"}}>Targets (per working day):</span>
        {[["📞 Calls",dailyCallTarget],["✅ Cadence",dailyCadTarget],["Combined",dailyCombTarget]].map(([lbl,[lo,hi]])=>(
          <span key={lbl} style={{fontSize:12,padding:"2px 10px",borderRadius:20,background:"rgba(41,53,93,.05)",color:"#808080",border:"0.5px solid rgba(41,53,93,.1)"}}>
            {lbl}: {lo}–{hi}
          </span>
        ))}
      </div>

      {/* Org summary tiles */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(6,minmax(0,1fr))",gap:10,marginBottom:14}}>
        {[
          {l:"Total accounts (BoB)",  v:orgAccts,  sub:`${csmRows.length} CSMs · ${(orgAccts/Math.max(csmRows.length,1)).toFixed(1)} avg`, col:"#29355D"},
          {l:"In cadence (active)",   v:orgActive, sub:`${orgAccts>0?Math.round(orgActive/orgAccts*100):0}% of book`, col:"#16a34a"},
          {l:"Onboarding (calls, avg/mo)", v:orgOnb.toFixed(1), sub:"avg unique clients/month, by email", col:"#2a78d6"},
          {l:"Actively working",      v:orgWorking.toFixed(1),sub:`cadence + calls avg · ${orgAccts>0?Math.round(orgWorking/orgAccts*100):0}% of book`, col:"#7c3aed"},
          {l:`Avg calls / day (${period.label})`,  v:fmt1(avgCalls), sub:`target ${dailyCallTarget[0]}–${dailyCallTarget[1]}`, col:"#29355D"},
          {l:`Avg cadence / day (${period.label})`,v:fmt1(avgCad),   sub:`target ${dailyCadTarget[0]}–${dailyCadTarget[1]}`, col:"#29355D"},
        ].map(t=>(
          <div key={t.l} style={S.tile}>
            <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:22,fontWeight:700,color:t.col,lineHeight:1,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:11,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      {/* Per-CSM table */}
      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>Per-CSM workload breakdown</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:900}}>
            <thead>
              <tr>
                <th style={{...S.th,textAlign:"left"}}>CSM</th>
                <th style={{...S.th,textAlign:"right"}}>BoB Accts</th>
                <th style={{...S.th,textAlign:"right",color:"#16a34a"}}>✅ Active (cadence)</th>
                <th style={{...S.th,textAlign:"right",color:"#2a78d6"}}>📞 Onboarding (avg/mo)</th>
                <th style={{...S.th,textAlign:"right",color:"#7c3aed"}}>🔥 Actively working</th>
                <th style={{...S.th,textAlign:"right"}}>Calls/day</th>
                <th style={{...S.th,textAlign:"center"}}>Call status</th>
                <th style={{...S.th,textAlign:"right"}}>Cad/day</th>
                <th style={{...S.th,textAlign:"center"}}>Cad status</th>
                <th style={{...S.th,textAlign:"right"}}>Combined</th>
                <th style={{...S.th,textAlign:"center"}}>Overall</th>
              </tr>
            </thead>
            <tbody>
              {csmRows.map(r => {
                const actPct = r.totalAccts>0 ? r.activeCount/r.totalAccts : null;
                const wrkPct = r.workingPct;
                return (
                  <tr key={r.name} style={{background:"#fff"}}>
                    <td style={{...S.td,fontWeight:600,textAlign:"left"}}>{dispName(r.name)}</td>
                    <td style={{...S.td,textAlign:"right",color:"#808080"}}>{r.totalAccts}</td>
                    <td style={{...S.td,textAlign:"right",color:"#16a34a",fontWeight:600}}>
                      {r.activeCount} {actPct!=null && <span style={{fontSize:11,color:"#aaa",fontWeight:400}}>({Math.round(actPct*100)}%)</span>}
                    </td>
                    <td style={{...S.td,textAlign:"right",color:"#2a78d6",fontWeight:600}}>
                      {fmt1(r.onboardingCount)}
                      <div style={{fontSize:10,color:"#aaa"}}>avg/mo · {r.onboardingMonths} mo data</div>
                    </td>
                    <td style={{...S.td,textAlign:"right",color:"#7c3aed",fontWeight:600}}>
                      {fmt1(r.workingCount)} {wrkPct!=null && <span style={{fontSize:11,color:"#aaa",fontWeight:400}}>({Math.round(wrkPct*100)}%)</span>}
                    </td>
                    <td style={{...S.td,textAlign:"right",fontWeight:600}}>
                      {fmt1(r.callsPerDay)}
                      <div style={{fontSize:10,color:"#aaa"}}>{r.callInPeriod} in period</div>
                    </td>
                    <td style={{...S.td,textAlign:"center"}}>{statusPill(r.callStatus)}</td>
                    <td style={{...S.td,textAlign:"right",fontWeight:600}}>
                      {fmt1(r.cadPerDay)}
                      <div style={{fontSize:10,color:"#aaa"}}>{r.cadInPeriod} in period</div>
                    </td>
                    <td style={{...S.td,textAlign:"center"}}>{statusPill(r.cadStatus)}</td>
                    <td style={{...S.td,textAlign:"right",fontWeight:600}}>{fmt1(r.combined)}</td>
                    <td style={{...S.td,textAlign:"center"}}>{statusPill(r.overallStatus)}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        <div style={{fontSize:11,color:"#aaa",marginTop:10,paddingTop:10,borderTop:"0.5px solid rgba(41,53,93,.06)"}}>
          Active = unique accounts w/ an open cadence touchpoint (no BoB name-matching) · Onboarding = average unique clients called per calendar month, deduped by email (a lifetime cumulative count would include years of former/reassigned clients and balloon past book size) · Actively working = Active + Onboarding avg (simple sum — the two sources use different identifiers, so this can double-count an account that's in both cadence and calls) · Calls/Cad per day = real activity in the selected period ÷ {elapsedDays} working day{elapsedDays===1?"":"s"} elapsed so far, not a projection.
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════
// STRATEGIC CONTENT CREATION (SCC) — CHURN VIEW
// Restricted to master + Chase Boyd (see canSeeSCC in App()).
// Live from CSV_SCC_CHURN. No hardcoded fallback: if the sheet is empty or
// unpublished, the view shows a clear "waiting on data" state.
// ═══════════════════════════════════════════════════════════════════════════

const SCC_AVOIDABLE_CATEGORIES = new Set(["Order/Process Error", "Billing / Payment Issue", "Cancellation -- No Reason Given", "Unspecified"]);
const SCC_NOT_TRUE_LOSS = new Set(["Retained / Active", "Reallocation"]); // asset still live, or spend just moved

// Parses the live "SCC Churn" sheet export into the same row shape SCCView
// works with. Column headers below match SCC_Churn_YTD.xlsx exactly — if the
// published sheet renames a column, update the fallbacks here rather than
// the row shape everywhere else.
function mapSCCChurn(rows) {
  if (!rows || rows.length === 0) return [];
  const parseDate = s => {
    const str = String(s||"").trim();
    if (!str) return null;
    const d = new Date(str);
    if (isNaN(d)) return null;
    return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
  };
  return rows.map(r => {
    const account = String(r["Account"] || r["Account "] || "").trim();
    if (!account) return null;
    const id  = String(r["Kgen/ EID/ Thryv ID"] || r["Kgen/EID/Thryv ID"] || "").replace(/[\t\n\r]/g,"").trim() || null;
    const ssmRaw = String(r["SSM"] || "").trim();
    const ssm = (!ssmRaw || ssmRaw.toUpperCase()==="N/A") ? null : ssmRaw;
    const date = parseDate(r["Date Churned"]);
    const qty  = parseInt(String(r["Quantity Churned"]||"1").replace(/[^0-9\-]/g,""), 10) || 1;
    const active = parseInt(String(r["Active"]||"0").replace(/[^0-9\-]/g,""), 10) === 1 ? 1 : 0;
    const category = String(r["Churn Category"] || "Unspecified").trim();
    const detail = String(r["Churn Sub-Category / Detail"] || r["Churn Sub-Category/Detail"] || "").trim();
    return {account, id, ssm, date, qty, active, category, detail};
  }).filter(Boolean);
}

const SCC_CATEGORY_READ = {
  "Client Hardship": "Uncontrollable — businesses closing, failing to launch, or unable to pay",
  "Order/Process Error": "Self-inflicted — double-keying and wrong-product adds; largely reversible",
  "Billing / Payment Issue": "Card declines, disputed charges, one account to collections",
  "Service Dissatisfaction": "Content quality gap — output did not meet expectations",
  "Downgrade Request": "Revenue retained at a lower tier, not a lost logo",
  "Client Preference (DIY/Competitor)": "Competitive / in-housing loss — hardest to win back",
  "Cancellation -- No Reason Given": "No save attempt documented; root cause unknown",
  "Unspecified": "Blank case notes — a reporting failure, not a churn reason",
  "Reallocation": "Budget moved elsewhere — wallet retained",
  "Retained / Active": "Logged as churn in error; asset is live",
};

// ── CONTESTS ────────────────────────────────────────────────────────────────
// Coaches & up. Each contest is a sub-tab; add new ones to CONTEST_TABS and
// render them in ContestsView.
// Published Google Sheet (same columns as the Microsoft Forms export). Fetched live — no upload needed.
const CSV_CAULDRON = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRiYN66PuGwyOhd2jC1gHVv5Zv1ub5vxTZU8uCQ5k1OXNbYL8NFHdonbmb7zzHpWkAooXv9P8LoCufo/pub?gid=1151691484&single=true&output=csv";
const CAULDRON_MIN_PER_SITE = 30; // comp time per launched + completed website
const CAULDRON_CAP_MIN = 480;    // contest cap: 8 hours of comp time per CSM (= 16 websites)
const CONTEST_TABS = [["cauldron","🎃 The Success Cauldron"]];

// Excel stores dates as serial numbers; convert to a JS Date holding the same wall-clock time in UTC.
function xlSerialToDate(v) {
  if (typeof v === "number" && isFinite(v)) return new Date(Math.round((v - 25569) * 86400 * 1000));
  return null;
}
// Google Sheets publishes dates as text (e.g. "10/1/2026 12:49:09" or "2026-10-01"). Convert to an Excel-style serial.
function toSerial(v) {
  if (typeof v === "number" && isFinite(v)) return v;
  const t = String(v==null?"":v).trim();
  if (!t) return null;
  let y,mo,d,h=0,mi=0,sec=0,ap="", m;
  if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:[ T,]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?$/))) {
    mo=+m[1]; d=+m[2]; y=+m[3]; if (y<100) y+=2000;
    h=+(m[4]||0); mi=+(m[5]||0); sec=+(m[6]||0); ap=(m[7]||"").toLowerCase();
  } else if ((m = t.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?/))) {
    y=+m[1]; mo=+m[2]; d=+m[3];
    h=+(m[4]||0); mi=+(m[5]||0); sec=+(m[6]||0); ap=(m[7]||"").toLowerCase();
  } else return null;
  if (ap==="pm" && h<12) h+=12;
  if (ap==="am" && h===12) h=0;
  return Date.UTC(y,mo-1,d,h,mi,sec)/86400000 + 25569;
}
function fmtXlDate(v) {
  const d = xlSerialToDate(v);
  if (d) return d.toLocaleDateString("en-US",{month:"short",day:"numeric",timeZone:"UTC"});
  return v ? String(v) : "";
}
function fmtXlDateTime(v) {
  const d = xlSerialToDate(v);
  if (!d) return "";
  return d.toLocaleDateString("en-US",{month:"short",day:"numeric",timeZone:"UTC"}) + ", " +
    d.toLocaleTimeString("en-US",{hour:"numeric",minute:"2-digit",timeZone:"UTC"});
}

// Turn the Microsoft Forms export (array of header→value objects) into clean submission rows.
// Headers carry stray non-breaking spaces, so match them after cleaning.
function parseCauldronSheet(objs) {
  const clean = k => String(k).replace(/\u00a0/g," ").trim().toLowerCase();
  const rows = [];
  (objs||[]).forEach(o => {
    const m = {};
    Object.keys(o).forEach(k => { m[clean(k)] = o[k]; });
    const get = prefix => { const k = Object.keys(m).find(k => k.startsWith(prefix)); return k===undefined ? "" : m[k]; };
    const str = v => String(v==null?"":v).replace(/\u00a0/g," ").replace(/\s+/g," ").trim();
    const type = str(get("submission type"));
    if (!type) return;
    // "Name" is the signed-in form user (reliable); "CSM Name" is typed free-text (variants like "Sam Frias").
    const signedIn = str(m["name"]);
    const typed = str(get("csm name"));
    const who = signedIn || typed;
    const acct = str(get("account name"));
    const fi = str(get("website fi number"));
    const isWeb = /website/i.test(type);
    rows.push({
      id: get("id"), ts: toSerial(get("completion time")),
      csm: dispName(norm(who) || who), team: str(get("csm team")), acct,
      type: type.replace(/\s*-\s*/," – ").replace(/\s*\$\s*/," $"),
      kind: isWeb ? "web" : "cash",
      fi, url: str(get("website url")), launched: toSerial(get("date the website was launched")) ?? str(get("date the website was launched")),
      test: /^test$/i.test(acct) || /^test$/i.test(fi) || /\btest\b/i.test(typed),
    });
  });
  return rows;
}

// Full CSV parser that respects quoted fields containing commas and line breaks.
function parseCSVText(text) {
  const rows = []; let row = [], cur = "", inQ = false;
  const t = String(text||"").replace(/^\uFEFF/,"");
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (inQ) {
      if (ch === '"') { if (t[i+1] === '"') { cur += '"'; i++; } else inQ = false; }
      else cur += ch;
    } else if (ch === '"') inQ = true;
    else if (ch === ",") { row.push(cur); cur = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && t[i+1] === "\n") i++;
      row.push(cur); cur = "";
      if (row.some(v=>v!=="")) rows.push(row);
      row = [];
    } else cur += ch;
  }
  row.push(cur);
  if (row.some(v=>v!=="")) rows.push(row);
  if (rows.length < 2) return [];
  const headers = rows[0].map(h=>h.trim());
  return rows.slice(1).map(r => { const o = {}; headers.forEach((h,j)=>{ o[h] = (r[j]||"").trim(); }); return o; });
}
async function fetchCauldron() {
  const controller = new AbortController();
  const tid = setTimeout(()=>controller.abort(), 20000);
  try {
    const res = await fetch(CSV_CAULDRON, {signal: controller.signal});
    if (!res.ok) throw new Error("HTTP "+res.status);
    const text = await res.text();
    if (!text || /<!DOCTYPE|<html/i.test(text.slice(0,200))) throw new Error("the sheet didn't return CSV (is it still published to the web?)");
    return parseCauldronSheet(parseCSVText(text));
  } finally { clearTimeout(tid); }
}

function ContestsView() {
  const [contestTab, setContestTab] = useState("cauldron");
  return (
    <div>
      {CONTEST_TABS.length > 1 && (
        <div style={{display:"flex",gap:2,background:"#ECEEF1",borderRadius:8,padding:3,marginBottom:16,width:"fit-content"}}>
          {CONTEST_TABS.map(([t,l])=>(
            <button key={t} onClick={()=>setContestTab(t)}
              style={{padding:"5px 14px",fontSize:12,fontWeight:500,border:"none",borderRadius:6,cursor:"pointer",
                background:contestTab===t?"#fff":"transparent",color:contestTab===t?"#29355D":"#808080",
                boxShadow:contestTab===t?"0 1px 3px rgba(0,0,0,.08)":"none"}}>{l}</button>
          ))}
        </div>
      )}
      {contestTab==="cauldron" && <CauldronView/>}
    </div>
  );
}

function CauldronView() {
  const [data, setData] = useState(null); // {rows, syncedAt}
  const [err, setErr] = useState("");
  const [loading, setLoading] = useState(true);

  const load = React.useCallback(() => {
    setLoading(true);
    fetchCauldron()
      .then(rows => { setData({rows, syncedAt:Date.now()}); setErr(""); })
      .catch(ex => setErr("Couldn't load the Success Cauldron sheet: "+(ex&&ex.message?ex.message:"unknown error")))
      .finally(() => setLoading(false));
  }, []);
  useEffect(() => { load(); const iv = setInterval(load, 120000); return () => clearInterval(iv); }, [load]);

  const rows = data ? data.rows : [];
  const real = rows.filter(r=>!r.test);
  const webs = real.filter(r=>r.kind==="web");
  const cash = real.filter(r=>r.kind==="cash");
  const tally = (arr,k) => {
    const m = {};
    arr.forEach(r => { m[r[k]||"—"] = (m[r[k]||"—"]||0)+1; });
    return Object.keys(m).map(n=>({name:n,n:m[n]})).sort((a,b)=>b.n-a.n||a.name.localeCompare(b.name));
  };
  const csmT = tally(webs,"csm"), teamT = tally(webs,"team");
  // Comp time is capped per CSM (8 hrs). Everything below — cards, standings, team totals, the log — uses the
  // capped minutes so the page never promises more than the contest pays out.
  const csmTeam = {}; webs.forEach(r => { if (!csmTeam[r.csm] && r.team) csmTeam[r.csm] = r.team; });
  const csmTc = csmT.map(c => { const raw = c.n*CAULDRON_MIN_PER_SITE; return {...c, raw, min:Math.min(raw,CAULDRON_CAP_MIN), capped: raw>CAULDRON_CAP_MIN}; });
  const teamAgg = {};
  csmTc.forEach(c => { const t = csmTeam[c.name]||"—"; if (!teamAgg[t]) teamAgg[t] = {name:t, n:0, min:0}; teamAgg[t].n += c.n; teamAgg[t].min += c.min; });
  const teamTc = Object.values(teamAgg).sort((a,b)=>b.n-a.n||a.name.localeCompare(b.name));
  const totalMin = csmTc.reduce((t,c)=>t+c.min,0);
  const atCap = csmTc.filter(c=>c.capped).length;
  const compMap = new Map(); { const used = {};   // per-submission payout: oldest first, stops at the cap
    [...rows].filter(r=>!r.test&&r.kind==="web").sort((a,b)=>(a.ts||0)-(b.ts||0)).forEach(r => {
      const u = used[r.csm]||0; const g = Math.max(0, Math.min(CAULDRON_MIN_PER_SITE, CAULDRON_CAP_MIN-u)); used[r.csm] = u+g; compMap.set(r,g);
    }); }
  const hrs = min => { const h=min/60; return (h%1===0?h:h.toFixed(1))+" hrs"; };
  const latestTs = rows.reduce((mx,r)=>r.ts&&r.ts>mx?r.ts:mx, 0);
  const medals = ["🥇","🥈","🥉"];
  const log = [...rows].sort((a,b)=>(b.ts||0)-(a.ts||0));
  const thS = (al) => ({padding:"8px 14px",textAlign:al||"left",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,whiteSpace:"nowrap"});
  const tdS = (al) => ({padding:"9px 14px",textAlign:al||"left",borderTop:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap"});
  const panel = {background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,overflow:"hidden"};
  const panelH = {fontSize:13,fontWeight:600,color:"#29355D",padding:"12px 16px",borderBottom:"0.5px solid rgba(41,53,93,.08)"};
  const hrefOf = u => "https://"+u.replace(/^https?:\/\//i,"");

  return (
    <div>
      <div style={{borderRadius:14,overflow:"hidden",marginBottom:16,lineHeight:0,boxShadow:"0 6px 24px rgba(0,0,0,.18)"}}>
        <img src={imgCauldron} alt="The Success Cauldron — October CSM Incentive" style={{width:"100%",height:"auto",display:"block"}}/>
      </div>

      <div style={{display:"flex",gap:10,alignItems:"center",flexWrap:"wrap",background:"#fff",border:"0.5px solid rgba(41,53,93,.1)",borderRadius:12,padding:"12px 16px",marginBottom:16}}>
        <div style={{flex:1,minWidth:220,fontSize:13,color:"#29355D"}}>
          {data ? <>
            <b>Live from the Success Cauldron sheet</b>
            <div style={{fontSize:12,color:"#808080",marginTop:2}}>{rows.length} submissions{latestTs?" · latest "+fmtXlDateTime(latestTs):""} · synced {new Date(data.syncedAt).toLocaleTimeString("en-US",{hour:"numeric",minute:"2-digit"})}</div>
          </> : <>
            <b>{loading?"Loading the Success Cauldron sheet…":"Not loaded"}</b>
          </>}
        </div>
        <button onClick={load} disabled={loading} style={{background:"transparent",color:"#29355D",border:"0.5px solid rgba(41,53,93,.2)",borderRadius:8,padding:"8px 16px",fontSize:13,fontWeight:500,cursor:loading?"default":"pointer",opacity:loading?.6:1}}>{loading?"Refreshing…":"↻ Refresh"}</button>
      </div>
      {err && <div style={{background:"rgba(220,38,38,.07)",color:"#991b1b",borderRadius:8,padding:"10px 14px",fontSize:13,marginBottom:16}}>{err}</div>}

      {data && (<>
        <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10,marginBottom:16}}>
          <div style={{background:"#141A3D",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"rgba(255,255,255,.6)",fontWeight:500}}>Comp time earned</div>
            <div style={{fontSize:28,fontWeight:600,color:"#fff",marginTop:6,lineHeight:1.1}}>{hrs(totalMin)}</div>
            <div style={{fontSize:12,color:"rgba(255,255,255,.55)",marginTop:6}}>{CAULDRON_MIN_PER_SITE} min per website · {hrs(CAULDRON_CAP_MIN)} cap per CSM{atCap>0?" · "+atCap+" at cap":""}</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>Websites launched</div>
            <div style={{fontSize:28,fontWeight:600,color:"#FF5000",marginTop:6,lineHeight:1.1}}>{webs.length}</div>
            <div style={{fontSize:12,color:"#808080",marginTop:6}}>launched &amp; FI completed</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>CSMs on the board</div>
            <div style={{fontSize:28,fontWeight:600,color:"#29355D",marginTop:6,lineHeight:1.1}}>{csmT.length}</div>
            <div style={{fontSize:12,color:"#808080",marginTop:6}}>{teamT.length} team{teamT.length===1?"":"s"}</div>
          </div>
          <div style={{background:"#ECEEF1",borderRadius:10,padding:"14px 16px"}}>
            <div style={{fontSize:12,textTransform:"uppercase",color:"#808080",fontWeight:500}}>Cash-reward entries</div>
            <div style={{fontSize:28,fontWeight:600,color:"#5378FC",marginTop:6,lineHeight:1.1}}>{cash.length}</div>
            <div style={{fontSize:12,color:"#808080",marginTop:6}}>product adds · no comp time</div>
          </div>
        </div>

        <div style={{display:"grid",gridTemplateColumns:"1.2fr 1fr",gap:12,marginBottom:16}}>
          <div style={panel}>
            <div style={panelH}>CSM standings <span style={{fontWeight:400,color:"#808080"}}>· websites launched</span></div>
            <div style={{overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                <thead><tr><th style={thS()}>CSM</th><th style={thS()}>Progress to {hrs(CAULDRON_CAP_MIN)} cap</th><th style={thS("right")}>Sites</th><th style={thS("right")}>Comp time</th></tr></thead>
                <tbody>
                  {csmTc.length===0 && <tr><td colSpan={4} style={{...tdS(),color:"#808080"}}>No launched websites yet.</td></tr>}
                  {csmTc.map((c,i)=>(
                    <tr key={c.name}>
                      <td style={{...tdS(),color:"#29355D"}}><span style={{display:"inline-block",width:22}}>{medals[i]||""}</span>{c.name}</td>
                      <td style={{...tdS(),minWidth:110}}><div style={{height:8,borderRadius:4,background:"rgba(41,53,93,.06)",overflow:"hidden"}}><div style={{height:"100%",width:Math.round(c.min/CAULDRON_CAP_MIN*100)+"%",background:"linear-gradient(90deg,#FF5000,#fbbf24)",borderRadius:4}}/></div></td>
                      <td style={{...tdS("right"),fontWeight:600}}>{c.n}</td>
                      <td style={tdS("right")}>{c.min} min{c.capped && <span title={(c.raw-c.min)+" min over the cap aren't paid"} style={{marginLeft:6,fontSize:11,fontWeight:600,color:"#FF5000"}}>CAP</span>}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
          <div style={panel}>
            <div style={panelH}>Team standings</div>
            <div style={{overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                <thead><tr><th style={thS()}>Team</th><th style={thS("right")}>Sites</th><th style={thS("right")}>Comp time</th></tr></thead>
                <tbody>
                  {teamTc.length===0 && <tr><td colSpan={3} style={{...tdS(),color:"#808080"}}>No launched websites yet.</td></tr>}
                  {teamTc.map((t,i)=>(
                    <tr key={t.name}>
                      <td style={{...tdS(),color:"#29355D"}}><span style={{display:"inline-block",width:22}}>{medals[i]||""}</span>{t.name}</td>
                      <td style={{...tdS("right"),fontWeight:600}}>{t.n}</td>
                      <td style={tdS("right")}>{hrs(t.min)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <div style={panel}>
          <div style={panelH}>All submissions <span style={{fontWeight:400,color:"#808080"}}>· newest first</span></div>
          <div style={{overflowX:"auto",maxHeight:520,overflowY:"auto"}}>
            <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
              <thead><tr>{["Date","CSM","Team","Account","Type","FI #","Website","Launched"].map(h=><th key={h} style={{...thS(),position:"sticky",top:0,background:"#fff"}}>{h}</th>)}<th style={{...thS("right"),position:"sticky",top:0,background:"#fff"}}>Comp time</th></tr></thead>
              <tbody>
                {log.map((r,i)=>{
                  const pill = r.test ? {t:"Test",bg:"rgba(128,128,128,.18)",c:"#808080"}
                    : r.kind==="web" ? {t:"Website",bg:"rgba(22,163,74,.12)",c:"#16a34a"}
                    : {t:r.type,bg:"rgba(83,120,252,.14)",c:"#5378FC"};
                  return (
                    <tr key={(r.id||"")+"-"+i} style={{opacity:r.test?.45:1}}>
                      <td style={tdS()}>{fmtXlDate(r.ts)}</td>
                      <td style={{...tdS(),color:"#29355D"}}>{r.csm}</td>
                      <td style={tdS()}>{r.team||"—"}</td>
                      <td style={tdS()}>{r.acct||"—"}</td>
                      <td style={tdS()}><span style={{fontSize:11,fontWeight:600,borderRadius:20,padding:"2px 9px",background:pill.bg,color:pill.c}}>{pill.t}</span></td>
                      <td style={tdS()}>{r.fi||"—"}</td>
                      <td style={tdS()}>{r.url ? <a href={hrefOf(r.url)} target="_blank" rel="noopener noreferrer" style={{color:"#5378FC",textDecoration:"none"}}>{r.url.replace(/^https?:\/\//i,"").replace(/\/$/,"").slice(0,34)}</a> : "—"}</td>
                      <td style={tdS()}>{r.kind==="web"?(fmtXlDate(r.launched)||"—"):"—"}</td>
                      <td style={{...tdS("right"),fontWeight:600}}>{r.kind==="web"&&!r.test ? (()=>{ const g = compMap.get(r)||0; return g>=CAULDRON_MIN_PER_SITE ? g+" min" : <span style={{color:"#FF5000"}}>{g>0?g+" min · cap":"0 min · over cap"}</span>; })() : "—"}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
        <div style={{fontSize:12,color:"#808080",lineHeight:1.55,marginTop:14}}>
          Standings update automatically as new form responses land in the sheet. Test entries are greyed out and not counted. CSMs are matched on the form's signed-in name rather than the typed "CSM Name" field. Cash-reward entries are listed but don't earn comp time. Comp time is capped at {hrs(CAULDRON_CAP_MIN)} per CSM; submissions past the cap stay in the log but pay 0 min.
        </div>
      </>)}
    </div>
  );
}

function SCCView({rows}) {
  const useRows = rows || [];

  if (useRows.length === 0) return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{background:"#fff",borderRadius:12,textAlign:"center",padding:"40px 20px",color:"#808080",boxShadow:"0 1px 4px rgba(41,53,93,.07)"}}>
        <div style={{fontSize:32,marginBottom:12}}>✍️</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Strategic Content — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the "SCC Churn" sheet is populated and published to populate this view.</div>
      </div>
    </div>
  );

  const grossQty   = useRows.reduce((s,r)=>s+r.qty, 0);
  const activeUnits = useRows.filter(r=>r.active===1).length; // each flagged row = 1 still-active unit, regardless of that row's qty
  const netQty     = grossQty - activeUnits;
  const accountsAffected = useRows.length;

  const avoidableQty = useRows.filter(r=>SCC_AVOIDABLE_CATEGORIES.has(r.category)).reduce((s,r)=>s+r.qty,0);
  const avoidablePct = grossQty>0 ? avoidableQty/grossQty : 0;

  const dated = useRows.filter(r=>r.date);
  const undated = useRows.length - dated.length;
  const minDate = dated.reduce((m,r)=> r.date<m?r.date:m, dated[0]?.date||"");
  const maxDate = dated.reduce((m,r)=> r.date>m?r.date:m, dated[0]?.date||"");
  const fmtMon = d => new Date(d+"T00:00:00").toLocaleDateString("en-US",{month:"short",year:"2-digit"});

  // ── By category ────────────────────────────────────────────────────────
  const byCategory = {};
  useRows.forEach(r=>{
    if (!byCategory[r.category]) byCategory[r.category] = {accounts:0, qty:0, active:0};
    byCategory[r.category].accounts++;
    byCategory[r.category].qty += r.qty;
    if (r.active===1) byCategory[r.category].active++;
  });
  const categoryRows = Object.entries(byCategory)
    .map(([cat,v])=>({cat, ...v, net:v.qty-v.active, pct:grossQty>0?v.qty/grossQty:0}))
    .sort((a,b)=>b.qty-a.qty);

  // ── By SSM ─────────────────────────────────────────────────────────────
  const bySsm = {};
  useRows.forEach(r=>{
    const key = r.ssm || "Unassigned / N-A";
    if (!bySsm[key]) bySsm[key] = {qty:0, cats:{}};
    bySsm[key].qty += r.qty;
    bySsm[key].cats[r.category] = (bySsm[key].cats[r.category]||0) + r.qty;
  });
  const ssmRows = Object.entries(bySsm).map(([ssm,v])=>{
    const topCat = Object.entries(v.cats).sort((a,b)=>b[1]-a[1])[0]?.[0] || "—";
    return {ssm, qty:v.qty, pct: grossQty>0?v.qty/grossQty:0, topCat};
  }).sort((a,b)=>b.qty-a.qty);

  // ── Monthly trend ──────────────────────────────────────────────────────
  const byMonth = {};
  dated.forEach(r=>{
    const mk = r.date.slice(0,7);
    byMonth[mk] = (byMonth[mk]||0) + r.qty;
  });
  const monthRows = Object.entries(byMonth).sort(([a],[b])=>a<b?-1:1);
  const maxMonthQty = Math.max(1, ...monthRows.map(([,q])=>q));

  // ── Key insights — computed fresh from useRows every render, not hand-
  // written. A static commentary list would silently go stale the moment the
  // underlying data changed, since nothing would prompt anyone to update it.
  const dynamicInsights = [];
  if (categoryRows.length > 0) {
    const top = categoryRows[0];
    // Which SSM contributes most to this specific top category?
    const ssmForTopCat = {};
    useRows.filter(r=>r.category===top.cat).forEach(r=>{
      const key = r.ssm || "Unassigned/N-A";
      ssmForTopCat[key] = (ssmForTopCat[key]||0) + r.qty;
    });
    const topSsmEntries = Object.entries(ssmForTopCat).sort((a,b)=>b[1]-a[1]);
    const concentration = topSsmEntries.length>0 ? topSsmEntries[0][1]/top.qty : 0;
    const concentrationNote = (topSsmEntries.length===1)
      ? ` — entirely on ${topSsmEntries[0][0]}'s book`
      : (concentration>=0.5 ? ` — ${Math.round(concentration*100)}% concentrated on ${topSsmEntries[0][0]}'s book` : "");
    dynamicInsights.push(`"${top.cat}" is the top category at ${Math.round(top.pct*100)}% of gross churn (${top.qty} units)${concentrationNote}.`);
  }
  dynamicInsights.push(`${Math.round(avoidablePct*100)}% of gross churn (${avoidableQty} units) falls into avoidable categories — order/process errors, billing issues, or no-reason cancellations.`);
  if (activeUnits > 0) {
    dynamicInsights.push(`${activeUnits} row${activeUnits===1?"":"s"} flagged "Retained/Active" — these inflate the gross total without reflecting real revenue loss; net churn (${netQty}) excludes them.`);
  }
  if (ssmRows.length > 0) {
    const topSsm = ssmRows[0];
    dynamicInsights.push(`${topSsm.ssm} has the most churn logged overall (${topSsm.qty} units, ${Math.round(topSsm.pct*100)}% of gross), most often in "${topSsm.topCat}".`);
  }
  if (monthRows.length >= 2) {
    const [lastMonth, lastQty] = monthRows[monthRows.length-1];
    const [prevMonth, prevQty] = monthRows[monthRows.length-2];
    const delta = lastQty - prevQty;
    if (delta !== 0) {
      dynamicInsights.push(`${fmtMon(lastMonth+"-01")} churn is ${delta>0?"up":"down"} ${Math.abs(delta)} unit${Math.abs(delta)===1?"":"s"} vs ${fmtMon(prevMonth+"-01")} — worth checking whether that's tied to a specific batch, campaign, or renewal cycle.`);
    }
  }

  // ── Still-live-asset accounts (false churn) ───────────────────────────
  const stillLive = useRows.filter(r=>r.active===1);

  // ── Spotlight: Service Dissatisfaction ────────────────────────────────
  const dissatisfaction = useRows.filter(r=>r.category==="Service Dissatisfaction");

  // ── Data integrity flags — computed, not hand-maintained, so this stays
  //    accurate as the live sheet changes: (1) any account name appearing
  //    more than once (normalized match — catches the same duplicate-keying
  //    pattern seen in the source workbook), (2) any row missing an ID, SSM,
  //    or churn date. A row can optionally carry a manual .flag string (used
  //    by the static fallback dataset) for a human-written note; the live
  //    CSV won't have that field, so this degrades gracefully to just the
  //    computed checks. ─────────────────────────────────────────────────
  const nameCounts = {};
  useRows.forEach(r=>{ const k=r.account.toLowerCase().trim(); nameCounts[k]=(nameCounts[k]||0)+1; });
  const duplicateNameRows = useRows.filter(r=>nameCounts[r.account.toLowerCase().trim()]>1);
  const manualFlags = useRows.filter(r=>r.flag);
  const missingFieldRows = useRows.filter(r=>!r.id || !r.ssm || !r.date);

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
    bar:(pct,color)=>(<div style={{display:"flex",alignItems:"center",gap:8}}>
      <div style={{flex:1,height:6,borderRadius:3,background:"rgba(41,53,93,.08)",overflow:"hidden",minWidth:60}}>
        <div style={{width:Math.min(100,pct*100)+"%",height:"100%",background:color}}/>
      </div>
      <span style={{fontSize:12,fontWeight:600,color:"#29355D",width:38,textAlign:"right"}}>{Math.round(pct*100)}%</span>
    </div>),
  };

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      {/* Header / cover strip */}
      <div style={{background:"#29355D",borderRadius:12,padding:"20px 24px",marginBottom:14,color:"#fff"}}>
        <div style={{fontSize:12,letterSpacing:"0.08em",opacity:.7,marginBottom:4}}>STRATEGIC CONTENT CREATION (SCC)</div>
        <div style={{fontSize:22,fontWeight:700,marginBottom:2}}>Churn Trends</div>
        <div style={{fontSize:13,opacity:.75}}>{fmtMon(minDate)} – {fmtMon(maxDate)} · updated as new rows are added to the source list</div>
      </div>

      {/* KPI tiles */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:10,marginBottom:14}}>
        {[
          {l:"Gross assets churned",  v:grossQty, sub:"Sum of Quantity Churned", col:"#29355D"},
          {l:"Still-active (false churn)", v:activeUnits, sub:"flagged Active — never truly lost", col:"#16a34a"},
          {l:"Net true churn",        v:netQty,   sub:"Gross less still-active units", col:"#dc2626"},
          {l:"Accounts affected",     v:accountsAffected, sub:"line items on the churn list", col:"#29355D"},
          {l:"Avoidable share",       v:Math.round(avoidablePct*100)+"%", sub:`${avoidableQty} of ${grossQty} — process/billing/unexplained`, col:"#d97706"},
        ].map(t=>(
          <div key={t.l} style={S.tile}>
            <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:22,fontWeight:700,color:t.col,lineHeight:1,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:11,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      {/* Monthly trend */}
      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:4}}>Monthly churn trend</div>
        <div style={{fontSize:12,color:"#808080",marginBottom:14}}>Assets churned (gross units) by month{undated>0?` · ${undated} record${undated===1?"":"s"} missing a churn date, excluded here`:""}</div>
        <div style={{display:"flex",alignItems:"flex-end",gap:10,height:140,paddingTop:10}}>
          {monthRows.map(([mk,qty])=>(
            <div key={mk} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:6}}>
              <div style={{fontSize:12,fontWeight:700,color:"#29355D"}}>{qty}</div>
              <div style={{width:"60%",height:Math.max(4,(qty/maxMonthQty)*90)+"px",background:"#FF5000",borderRadius:"4px 4px 0 0"}}/>
              <div style={{fontSize:11,color:"#808080"}}>{fmtMon(mk+"-01")}</div>
            </div>
          ))}
        </div>
      </div>

      {/* Category + SSM side by side */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginBottom:14}}>
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>Churn by category</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={{...S.th,textAlign:"left"}}>Category</th>
              <th style={{...S.th,textAlign:"right"}}>Qty</th>
              <th style={{...S.th,textAlign:"left"}}>% of gross</th>
            </tr></thead>
            <tbody>
              {categoryRows.map(c=>(
                <tr key={c.cat}>
                  <td style={{...S.td,textAlign:"left"}} title={SCC_CATEGORY_READ[c.cat]||""}>
                    {c.cat}{SCC_NOT_TRUE_LOSS.has(c.cat) && <span style={{fontSize:10,color:"#16a34a",marginLeft:6}}>not a loss</span>}
                  </td>
                  <td style={{...S.td,textAlign:"right",fontWeight:600}}>{c.qty}</td>
                  <td style={{...S.td,minWidth:120}}>{S.bar(c.pct,"#FF5000")}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>Churn by Success Service Manager (SSM)</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={{...S.th,textAlign:"left"}}>SSM</th>
              <th style={{...S.th,textAlign:"right"}}>Qty</th>
              <th style={{...S.th,textAlign:"left"}}>Top driver</th>
            </tr></thead>
            <tbody>
              {ssmRows.map(s=>(
                <tr key={s.ssm}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{s.ssm}</td>
                  <td style={{...S.td,textAlign:"right",fontWeight:600}}>{s.qty} <span style={{color:"#aaa",fontWeight:400}}>({Math.round(s.pct*100)}%)</span></td>
                  <td style={{...S.td,textAlign:"left",fontSize:11,color:"#808080"}}>{s.topCat}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Still-live-asset accounts */}
      {stillLive.length>0 && (
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#16a34a",marginBottom:4}}>✅ Accounts with a still-live asset ({stillLive.length})</div>
          <div style={{fontSize:12,color:"#808080",marginBottom:14}}>These aren't full client losses — the account still has an active asset even though part of what they had churned.</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={{...S.th,textAlign:"left"}}>Account</th>
              <th style={{...S.th,textAlign:"left"}}>SSM</th>
              <th style={{...S.th,textAlign:"left"}}>Note</th>
            </tr></thead>
            <tbody>
              {stillLive.map(r=>(
                <tr key={r.account}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{r.account}</td>
                  <td style={{...S.td,textAlign:"left"}}>{r.ssm||"—"}</td>
                  <td style={{...S.td,textAlign:"left",fontSize:11,color:"#808080"}}>{r.detail}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {/* Spotlight: Service Dissatisfaction */}
      {dissatisfaction.length>0 && (
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:4}}>🔦 Spotlight: Service Dissatisfaction ({dissatisfaction.length})</div>
          <div style={{fontSize:12,color:"#808080",marginBottom:14}}>Clients who churned specifically because content or ad performance didn't meet expectations — the category most directly tied to the quality of the work itself.</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <th style={{...S.th,textAlign:"left"}}>Account</th>
              <th style={{...S.th,textAlign:"left"}}>SSM</th>
              <th style={{...S.th,textAlign:"left"}}>Date</th>
              <th style={{...S.th,textAlign:"left"}}>Detail</th>
            </tr></thead>
            <tbody>
              {dissatisfaction.map(r=>(
                <tr key={r.account}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{r.account}</td>
                  <td style={{...S.td,textAlign:"left"}}>{r.ssm||"—"}</td>
                  <td style={{...S.td,textAlign:"left"}}>{r.date?fmtMon(r.date):"—"}</td>
                  <td style={{...S.td,textAlign:"left",fontSize:11,color:"#808080"}}>{r.detail||"—"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {/* Data integrity flags — computed + manually noted */}
      {(manualFlags.length>0 || missingFieldRows.length>0 || duplicateNameRows.length>0) && (
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#d97706",marginBottom:14}}>⚠ Data integrity flags</div>
          <ul style={{margin:0,paddingLeft:18,fontSize:12,color:"#29355D",lineHeight:1.8}}>
            {manualFlags.map(r=>(
              <li key={r.account+"-manual"}><b>{r.account}</b> — {r.flag}</li>
            ))}
            {duplicateNameRows.filter(r=>!manualFlags.includes(r)).map(r=>(
              <li key={r.account+"-dup"}><b>{r.account}</b> — appears more than once on the churn list; check for duplicate keying or a possible near-duplicate account name</li>
            ))}
            {missingFieldRows.filter(r=>!manualFlags.includes(r)&&!duplicateNameRows.includes(r)).map(r=>(
              <li key={r.account+"-missing"}><b>{r.account}</b> — missing {[!r.id&&"account ID",!r.ssm&&"SSM",!r.date&&"churn date"].filter(Boolean).join(", ")}</li>
            ))}
          </ul>
        </div>
      )}

      {/* Key insights & recommendations */}
      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>💡 Key insights & recommendations</div>
        <ul style={{margin:0,paddingLeft:18,fontSize:13,color:"#29355D",lineHeight:1.9}}>
          {dynamicInsights.map((t,i)=><li key={i}>{t}</li>)}
        </ul>
        <div style={{fontSize:11,color:"#aaa",marginTop:14,paddingTop:10,borderTop:"0.5px solid rgba(41,53,93,.06)"}}>
          Source: live "SCC Churn" sheet — refreshes automatically as rows are added or edited.
          {" "}All figures on this page, including the insights above, are computed fresh from the full current row list every time this page loads — not copied from the workbook's Exec Summary tab (whose own formulas are scoped to a fixed row range and go stale as new rows are appended) and not hand-written commentary that could drift from what the data actually shows.
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════
// FULFILLMENT ITEMS — live from CSV_FI ("FIs Needing Action" sheet). No
// hardcoded fallback: if the sheet is empty or unpublished, the view shows a
// clear "waiting on data" state rather than silently substituting old data.
//
// FI Type rule: UDAC contains "SOC" -> Social FI; UDAC contains "WEB" or
// "SITE" -> Website FI.
//
// Coach mapping: the raw "Onboarding Form: CSM Coach Name" field has no space
// between first/last name (e.g. "ChaseBoyd", "MiaO'Dirling"). Two coach names
// seen in this data — "CarrieReece" and "JacobBaldwin" — do NOT match anyone
// in the COACHES roster at all. "KendraLeary" doesn't match either; COACHES
// has "Kendra Morelli" for that team, so I'm ASSUMING they're the same person
// (name change?) — flagged in the UI banner below rather than silently
// guessing. Confirm all three before relying on coach-filtered FI views.
// ═══════════════════════════════════════════════════════════════════════════
const FI_COACH_EMAIL_MAP = {
  "AaronTaylor": "aaron.taylor@thryv.com",
  "ChaseBoyd": "chase.boyd@thryv.com",
  "MiaO'Dirling": "odirlm01@thryv.com",
  "TrishaStalnaker": "trisha.stalnaker@thryv.com",
  "KendraLeary": "kendra.morelli@thryv.com", // ASSUMPTION — confirm this is the same person as "Kendra Morelli"
  "ElizabethWhite": "elizabeth.white@thryv.com", // ASSUMPTION — pattern-matched from the 4 confirmed entries above (no-space CamelCase), not independently verified against the live sheet; my fetch tool hit a temporary block while checking this. If Elizabeth White's team still shows zero FIs after this deploys, the raw coach string may be spelled differently than assumed here.
  "NewellGodwin": "newell.godwin@thryv.com", // Same caveat as ElizabethWhite above — pattern-matched, not independently verified.
  // "CarrieReece" and "JacobBaldwin" intentionally have no entry — see banner in FulfillmentView
};

// Parses the live "FIs Needing Action" sheet export into the same row shape
// FulfillmentView and the My Dashboard card already work with. Column headers
// match fis.xlsx exactly (verified against a fresh live pull on 2026-08-21).
// Talk Time — daily-overwrite export, pivot-style: each agent gets a
// header row (only the Agent column populated with their name, every
// other column blank), followed by daily detail rows where the "Agent"
// column actually holds a date instead. Confirmed directly against the
// live sheet — durations are plain "H:MM:SS" text, not a time-of-day
// format, so they're parsed as elapsed seconds, not clock time.
// Talk Time — daily-overwrite export, pivot-style: each agent gets a
// header row (only the Agent column populated with their name, every
// other column blank), followed by daily detail rows where the "Agent"
// column actually holds a date instead. Confirmed directly against the
// live sheet — durations are plain "H:MM:SS" text, not a time-of-day
// format, so they're parsed as elapsed seconds, not clock time.
// Returns per-day records (not pre-aggregated) so a date filter can be
// applied first — needed once this sheet accumulates more than one
// reporting window's worth of history.
function mapTalkTime(rows) {
  if (!rows || rows.length === 0) return [];
  const parseHMS = s => {
    const str = String(s||"").trim();
    if (!str) return 0;
    const parts = str.split(":").map(Number);
    if (parts.length !== 3 || parts.some(isNaN)) return 0;
    return parts[0]*3600 + parts[1]*60 + parts[2];
  };
  const isBlank = v => v===undefined || v===null || String(v).trim()==="";

  const records = [];
  let currentAgent = null;
  rows.forEach(r => {
    const agentField = String(r["Agent"]||"").trim();
    if (isBlank(r["Accepted"])) {
      // Header row — this is a real agent name, not a date
      currentAgent = agentField;
      return;
    }
    if (!currentAgent || !agentField) return;
    const date = new Date(agentField);
    if (isNaN(date)) return;
    const accepted = parseInt(String(r["Accepted"]).replace(/[^0-9\-]/g,""),10) || 0;
    const seconds = parseHMS(r["Total Talk Time"]);
    records.push({agentRaw: currentAgent, csm: norm(currentAgent)||currentAgent, date, seconds, accepted});
  });
  return records;
}

// Aggregates mapTalkTime's per-day records into per-CSM totals, after
// whatever date filtering the caller has already applied.
function aggregateTalkTime(records) {
  const byAgent = {};
  records.forEach(rec => {
    if (!byAgent[rec.csm]) byAgent[rec.csm] = {agentRaw: rec.agentRaw, totalSeconds:0, daysWithCalls:0, daysLogged:0, accepted:0};
    const a = byAgent[rec.csm];
    a.totalSeconds += rec.seconds;
    a.daysLogged++;
    if (rec.seconds > 0) a.daysWithCalls++;
    a.accepted += rec.accepted;
  });
  return Object.entries(byAgent).map(([csm, a]) => ({
    agentRaw: a.agentRaw,
    csm,
    totalSeconds: a.totalSeconds,
    daysWithCalls: a.daysWithCalls,
    daysLogged: a.daysLogged,
    avgDailySeconds: a.daysWithCalls>0 ? a.totalSeconds/a.daysWithCalls : 0,
    accepted: a.accepted,
  }));
}

function mapFI(rows) {
  if (!rows || rows.length === 0) return [];
  const mapped = rows.map(r => {
    const fiOwner = String(r["Fulfillment Item: Owner Name"]||"").trim();
    const account = String(r["Account"]||"").trim();
    if (!fiOwner || !account) return null;
    const udac = String(r["UDAC"]||"").toUpperCase();
    const fiType = udac.includes("SOC") ? "Social FI"
                 : (udac.includes("WEB") || udac.includes("SITE")) ? "Website FI"
                 : "Other";
    const aging = parseFloat(String(r["Function Aging (Days)"]||"0").replace(/[^0-9.\-]/g,"")) || 0;
    // Total lifetime of the FI record itself since creation — unlike
    // Function Aging, this does NOT reset when the FI moves to a new
    // Current Function, so it tracks overall age regardless of stage.
    const totalAging = parseFloat(String(r["Fulfillment Item Aging (Days)"]||"0").replace(/[^0-9.\-]/g,"")) || 0;
    const designReviewRaw = String(r["Design Review"]||"").trim();
    const designReviewDate = designReviewRaw ? new Date(designReviewRaw) : null;
    // Has a real time-of-day component (e.g. "9/8/2026 9:15 AM"), unlike
    // Design Review which is date-only — needed for a true 24h SLA check
    // on Consultation, not just a midnight-of-today comparison. These two
    // are effectively mutually exclusive per row (confirmed against the
    // real export — an account has one or the other, essentially never
    // both) — whichever is populated is the account's relevant next
    // scheduled call for the Consultation SLA check.
    const mcActivationRaw = String(r["Onboarding Form: Activation Call 1"]||"").trim();
    const mcActivationDate = mcActivationRaw ? new Date(mcActivationRaw) : null;
    const kickoffRaw = String(r["Onboarding Form: Kickoff Call"]||"").trim();
    const kickoffDate = kickoffRaw ? new Date(kickoffRaw) : null;
    return {
      fiType,
      coach: String(r["Onboarding Form: CSM Coach Name"]||"").trim(),
      fiOwner,
      ofOwner: String(r["Onboarding Form Owner"]||"").trim(),
      account,
      func: String(r["Current Function"]||"").trim(),
      aging,
      totalAging,
      fiNum: String(r["Fulfillment Item: Fulfillment Item ID"]||"").trim(),
      ofNum: String(r["Onboarding Form: Onboarding Form ID"]||"").trim(),
      designReview: (designReviewDate && !isNaN(designReviewDate)) ? designReviewDate : null,
      mcActivationCall: (mcActivationDate && !isNaN(mcActivationDate)) ? mcActivationDate : null,
      kickoffCall: (kickoffDate && !isNaN(kickoffDate)) ? kickoffDate : null,
    };
  }).filter(Boolean);

  // A real Fulfillment Item ID should be unique to one real item — if the
  // same ID shows up on multiple rows, that's a duplicate row from however
  // the export was generated (e.g. a join fan-out), not a genuinely
  // distinct fulfillment item. Collapse those. For the rare row with a
  // blank ID, fall back to every visible field matching exactly, so only
  // true duplicates get merged and nothing genuinely different is hidden.
  const seen = new Set();
  const deduped = [];
  mapped.forEach(r => {
    const key = r.fiNum ? "id:"+r.fiNum : "fallback:"+[r.fiType,r.coach,r.fiOwner,r.ofOwner,r.account,r.func,r.aging,r.totalAging,r.ofNum].join("|");
    if (seen.has(key)) return;
    seen.add(key);
    deduped.push(r);
  });
  return deduped;
}

// ── Live Q3 SF-based BoB join ────────────────────────────────────────────
// Mirrors the exact methodology from q3_BoB_8-25.xlsx's "SF retention detail"
// / "BoB Retention" tabs:
//   - BOQ = sum of per-L2-line "Q3 BoQ" values for that EID, from the
//     Q3 BoQ export (CSM always comes from this side when the EID exists here).
//   - Current = "SaaS Revenue" for that EID from the Current SaaS Revenue
//     export (a fresh Salesforce pull, account-level).
//   - An EID with no BOQ record ("Added") counts its current value as its own
//     BOQ — 100% retained by definition — rather than showing as an
//     undefined/infinite increase.
//   - An EID with no current record ("Lost") keeps its BOQ with current = 0.
// CAUTION: "SaaS Revenue" on the Current side is in LOCAL CURRENCY
// (USD/AUD/NZD) and is NOT FX-converted — several CSMs (Dave Crisler, Sylvia
// Appla, Warda Gul, Matt Daly, Tracy-Ann Gaudencio, etc.) have AU/NZ books, so
// summed dollar totals blend currencies as if they were equivalent. This
// matches the source workbook's own known limitation — it isn't something
// introduced here — but it means any BOQ/Current $ total that spans those
// CSMs is not a true apples-to-apples USD figure.
function buildSFBobRows(boqRows, curRows) {
  if ((!boqRows || boqRows.length===0) && (!curRows || curRows.length===0)) return [];

  const pf = v => {
    let s = String(v||"0").trim();
    const neg = s.startsWith("(") && s.endsWith(")");
    s = s.replace(/[^0-9.\-]/g,"");
    const x = parseFloat(s);
    return isNaN(x) ? 0 : (neg ? -Math.abs(x) : x);
  };

  // BOQ side — sum per EID across L2 lines, capture CSM name (raw "Last, First")
  const boqByEid = {}; // eid -> {csm, boq}
  (boqRows||[]).forEach(r => {
    const eid = String(r["Enterprise ID"]||"").trim().toUpperCase();
    if (!eid) return;
    const csm = String(r["CSM Name"]||"").trim();
    const val = pf(r["Q3 BoQ"] ?? r["End of Quarter"]);
    if (!boqByEid[eid]) boqByEid[eid] = {csm, boq: 0, acct: String(r["Account Name"]||"").trim()};
    boqByEid[eid].boq += val;
    if (!boqByEid[eid].csm && csm) boqByEid[eid].csm = csm;
  });

  // Current side — one row per account already
  const curByEid = {}; // eid -> {csm, cur, acct}
  (curRows||[]).forEach(r => {
    const eid = String(r["Enterprise Id"]||r["Enterprise ID"]||"").trim().toUpperCase();
    if (!eid) return;
    curByEid[eid] = {
      csm: String(r["Client Success Manager"]||"").trim(),
      cur: pf(r["SaaS Revenue"]),
      acct: String(r["Account Name"]||"").trim(),
    };
  });

  const allEids = new Set([...Object.keys(boqByEid), ...Object.keys(curByEid)]);
  const rows = [];
  allEids.forEach(eid => {
    const b = boqByEid[eid];
    const c = curByEid[eid];
    const cur = c ? c.cur : 0;
    const boqRaw = b ? b.boq : 0;
    const isAdded = !b; // no BOQ record at all for this EID
    const boq = isAdded ? cur : boqRaw; // Added accounts: BOQ = current, 100% retained
    const csm = (b && b.csm) || (c && c.csm) || "";
    const acct = (b && b.acct) || (c && c.acct) || "";
    let status;
    if (isAdded) status = "Added";
    else if (!c || cur===0) status = "Lost";
    else if (cur > boq) status = "Increase";
    else if (cur < boq) status = "Decrease";
    else status = "No Change";
    if (!csm) return; // can't attribute to anyone — drop rather than show blank
    // Drop rows for anyone no longer a valid/active CSM (departed, typo'd
    // name that never resolved, etc.) — otherwise their old raw sheet rows
    // keep showing up here forever, since this join only normalizes names,
    // it never checked roster validity. This is what let a departed CSM's
    // stale numbers keep appearing in Book of Business after removal.
    if (!isValidCSM(normalizeSFCsmName(csm))) return;
    rows.push([csm, eid, acct, Math.round(boq*100)/100, Math.round(cur*100)/100, status]);
  });
  return rows;
}

// Normalizes a CSM name from either SF BoB source to the canonical roster
// name: handles "Last, First" (from the BoQ side) as well as plain "First
// Last" (already the format the Current Revenue side uses).
function normalizeSFCsmName(raw) {
  const s = String(raw||"").trim();
  if (!s) return "";
  if (s.includes(",")) {
    const [last, first] = s.split(",", 2);
    const swapped = (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
    return norm(swapped) || swapped;
  }
  return norm(s) || s;
}

// Rolls the live/pre-build SF BoB row list up to one summary object per CSM —
// this is the single source every dashboard surface (Leaderboard, Coaching,
// Digest, My Dashboard, AI Coach) should read Q3 retention/net-change from,
// so they can't silently drift out of sync with each other or with the Book
// of Business tab itself.
function summarizeSFBobByCsm(sfBobRows) {
  const byCsm = {};
  (sfBobRows||[]).forEach(([csmRaw, eid, acct, boq, cur, status]) => {
    const csm = normalizeSFCsmName(csmRaw);
    if (!csm) return;
    if (!byCsm[csm]) byCsm[csm] = {boq:0, cur:0, accts:0, increaseCount:0, decreaseCount:0, cancelledCount:0, addedCount:0};
    const g = byCsm[csm];
    g.boq += boq; g.cur += cur; g.accts++;
    if (status==="Increase")  g.increaseCount++;
    if (status==="Decrease")  g.decreaseCount++;
    if (status==="Lost")      g.cancelledCount++;
    if (status==="Added")     g.addedCount++;
  });
  Object.values(byCsm).forEach(g => {
    g.net = g.cur - g.boq;
    g.ret = g.boq > 0 ? g.cur/g.boq : null;
  });
  return byCsm;
}

// ── Account-detail lookups, built from the Current SaaS Revenue export ─────
// Two different join keys because Calls and Cadence touchpoints don't carry
// the same identifying information:
//   - Calls carry a real Client Email — a genuine shared key, so this join is
//     reliable. One real gap: Current SaaS Revenue lists exactly one email
//     per account (the primary contact), so a call booked under a second
//     contact's email at the same company won't match even though it's the
//     same account.
//   - Cadence touchpoints only carry a plain account NAME string — no EID, no
//     email. This join can only be a normalized-name match, which is exactly
//     the class of bug (LLC vs L.L.C., punctuation, abbreviations, DBA vs
//     legal name) this app has hit repeatedly for company names. Treat any
//     match here as "probably right," not "definitely right."
const normAcctName = s => String(s||"").toLowerCase().trim()
  .replace(/[.,'"]/g, "")
  .replace(/\b(llc|inc|corp|co|ltd|the)\b/g, "")
  .replace(/\s+/g, " ")
  .trim();

function buildEmailToAccountMap(curRows) {
  const map = {};
  (curRows||[]).forEach(r => {
    const email = String(r["Email"]||"").toLowerCase().trim();
    if (!email) return;
    map[email] = {
      account: String(r["Account Name"]||"").trim(),
      eid: String(r["Enterprise Id"]||r["Enterprise ID"]||"").trim().toUpperCase(),
      csm: String(r["Client Success Manager"]||"").trim(),
      revenue: parseFloat(String(r["SaaS Revenue"]||"0").replace(/[^0-9.\-]/g,""))||0,
      currency: String(r["SaaS Revenue Currency"]||"").trim(),
    };
  });
  return map;
}

function buildAcctNameToAccountMap(curRows) {
  const map = {};
  (curRows||[]).forEach(r => {
    const acctName = String(r["Account Name"]||"").trim();
    if (!acctName) return;
    const key = normAcctName(acctName);
    if (!key) return;
    map[key] = {
      account: acctName,
      eid: String(r["Enterprise Id"]||r["Enterprise ID"]||"").trim().toUpperCase(),
      csm: String(r["Client Success Manager"]||"").trim(),
      revenue: parseFloat(String(r["SaaS Revenue"]||"0").replace(/[^0-9.\-]/g,""))||0,
      currency: String(r["SaaS Revenue Currency"]||"").trim(),
    };
  });
  return map;
}

// ── Account coverage, per CSM ────────────────────────────────────────────
// Three independent counts, each from a different live source, answering:
// how many accounts are actually in this CSM's book, how many of those are
// they actively touching via cadence, and how many currently have an open
// onboarding engagement (CER Assigned, any status other than Completed). A
// big gap between these numbers is the point — e.g. a large book with very
// few cadence accounts flags accounts nobody's actually working.
// ── Billing-based Q3 BoB (Sept 2026) ────────────────────────────────────────
// New source of truth per the user: "Current Quarter Book of Business Billing
// Detail" — one row per account+L2 line, with real monthly revenue (BoQ,
// Month 1/2/3 Revenue). Validated against the real file before building:
//   - The file embeds per-CSM subtotal rows (Enterprise ID literally reads
//     "Count N / 11070") — these MUST be filtered out or every CSM's numbers
//     roughly double.
//   - Added vs Increase: group by Enterprise ID first. A line that goes
//     blank then reappears counts as "Added" only if NO line for that EID
//     has revenue in both BoQ and the immediately-prior period (proof the
//     account was never confirmed active before this). If such a line
//     exists elsewhere, the reappearance is an "Increase" on an
//     already-proven-active account. Verified this exactly reproduces the
//     file's own examples (Christy's Cabinetry = Added, no stable line;
//     The Law Office of W. Randall Holcomb = Increase, has a stable line).
//   - Pacing: a blank in the LATEST available period doesn't mean lost
//     revenue — it usually means that account hasn't billed yet this cycle.
//     Per the user: "make it an assumption that revenue would continue."
//     Carry forward the last known non-blank value as Current, but flag it
//     as pacing (assumed) rather than confirmed. Verified this reproduces
//     the source file's own "Month 2 Retention" EXACTLY (91.834% for MJ
//     Brielmann, to the decimal) when pacing is disabled — proving this
//     matches their trusted calculation before the pacing adjustment is
//     even applied.
// New event-based methodology (replaces the old single-file monthly-revenue
// approach). Two sources combine: the roster (every account, regardless of
// activity, with its true Quarter Beginning amount) and the detail feed
// (only rows where a real invoice-level increase/decrease/cancel happened,
// already deduplicated by account+invoice-week upstream). An account with
// zero rows in the detail feed had zero net change all quarter — correctly
// "No Change" by construction, not because of a bug. Validated against the
// live "summary" tab: Decrease matched exactly across all 60 CSMs tested;
// Increase/Cancel matched on the large majority; the residual gap is small
// enough in dollar terms to be timing differences between snapshot pulls,
// not a logic error — see conversation history for the full validation.
function buildBillingBobRowsFromEvents(rosterRows, detailRows) {
  const lfSwap = raw => {
    const s = String(raw||"").trim();
    if (!s) return "";
    if (s.includes(",")) {
      const [last, first] = s.split(",", 2);
      return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
    }
    return s;
  };
  const pf = v => {
    if (v===null||v===undefined||v==="") return null;
    let s = String(v).trim();
    if (!s) return null;
    const neg = s.startsWith("(") && s.endsWith(")");
    s = s.replace(/[^0-9.\-]/g,""); // strips $ and , along with anything else non-numeric
    if (!s) return null;
    const x = parseFloat(s);
    return isNaN(x) ? null : (neg ? -Math.abs(x) : x);
  };
  const isZero = v => Math.abs(v) < 0.01;
  // "7/1/2026" -> 202607, for simple chronological comparison
  const monthKey = s => {
    const m = String(s||"").trim().match(/^(\d+)\/\d+\/(\d+)$/);
    if (!m) return null;
    return parseInt(m[2],10)*100 + parseInt(m[1],10);
  };

  // Roster: one row per Enterprise ID, regardless of activity this quarter
  const roster = {};
  (rosterRows||[]).forEach(r => {
    const eid = String(r["master_eid_subscription_recurly"]||"").trim().toUpperCase();
    if (!eid) return;
    const csmRaw = String(r["name_csm_account_sf"]||"").trim();
    if (!csmRaw) return;
    const account = String(r["account_name_subscription_recurly"]||"").trim();
    const boq = pf(r["quarter_beginning_amount"]) || 0;
    if (!roster[eid]) roster[eid] = {csmRaw, account, boq};
  });

  // Find the latest month present in the feed — that's the current,
  // still-in-progress month (invoices keep posting through it all month
  // long), so it belongs in the "paced" total but not the "confirmed" one.
  // Every earlier month is fully closed out and safe to call confirmed.
  let latestMonth = null;
  (detailRows||[]).forEach(r => {
    const mk = monthKey(r["invoice_month"]) ?? monthKey(r["reporting_month"]);
    if (mk!=null && (latestMonth==null || mk>latestMonth)) latestMonth = mk;
  });

  // Detail: sum every real increase/decrease/cancel event per account —
  // netAll across every month reported so far (the "paced" figure), and
  // netConfirmed excluding whichever month is still in progress (the
  // "QTD confirmed" figure, matching what the source's own retention math
  // is built on).
  const netAllByEid = {};
  const netConfirmedByEid = {};
  const detailRep = {}; // fallback csm/account info, for any EID missing from the roster
  (detailRows||[]).forEach(r => {
    const eid = String(r["master_eid_subscription_recurly"]||"").trim().toUpperCase();
    if (!eid) return;
    const inc = pf(r["account_increase_amount"]) || 0;
    const dec = pf(r["account_decrease_amount"]) || 0;
    const can = pf(r["account_cancel_amount"]) || 0;
    const delta = inc + dec + can;
    netAllByEid[eid] = (netAllByEid[eid]||0) + delta;
    const mk = monthKey(r["invoice_month"]) ?? monthKey(r["reporting_month"]);
    if (mk!=null && latestMonth!=null && mk<latestMonth) {
      netConfirmedByEid[eid] = (netConfirmedByEid[eid]||0) + delta;
    }
    if (!detailRep[eid]) detailRep[eid] = {
      csmRaw: String(r["name_csm_account_sf"]||"").trim(),
      account: String(r["account_name_subscription_recurly"]||"").trim(),
    };
  });

  const rows = [];
  const makeRow = (eid, csmRaw, account, boq, netAll, netConfirmed) => {
    if (!csmRaw) return null;
    const current = boq + netAll;
    const qtdCurrent = boq + netConfirmed;
    let status;
    if (isZero(boq) && current>0.01) status = "Added";
    else if (boq>0.01 && isZero(current)) status = "Lost";
    else if (netAll > 0.01) status = "Increase";
    else if (netAll < -0.01) status = "Decrease";
    else status = "No Change";
    const csm = typeof normalizeSFCsmName === "function" ? normalizeSFCsmName(csmRaw) : (norm(lfSwap(csmRaw))||lfSwap(csmRaw));
    return {
      csm, eid, account,
      boq: Math.round(boq*100)/100,
      current: Math.round(current*100)/100,
      qtdCurrent: Math.round(qtdCurrent*100)/100,
      status, pacing: false, lastConfirmed: "Event-based",
    };
  };

  Object.entries(roster).forEach(([eid, g]) => {
    const row = makeRow(eid, g.csmRaw, g.account, g.boq, netAllByEid[eid]||0, netConfirmedByEid[eid]||0);
    if (row) rows.push(row);
  });
  // Defensive: an EID with real events but missing from the roster (should
  // be rare — the roster is meant to cover every account)
  Object.entries(detailRep).forEach(([eid, g]) => {
    if (roster[eid]) return;
    const row = makeRow(eid, g.csmRaw, g.account, 0, netAllByEid[eid]||0, netConfirmedByEid[eid]||0);
    if (row) rows.push(row);
  });

  return rows;
}

// ── Q3 FINAL BoB builder ───────────────────────────────────────────────────
// Input: raw CSV rows of the Domo "CSM B o B - Detail Table" (product-line level,
// Beginning of Quarter + End of Quarter only — no monthly columns).
// Output: one row per Enterprise ID with account-level status (Added / Increase /
// Decrease / Cancelled / No Change) plus the product lines behind it, so a coach
// can see exactly which line moved when challenging an account.
function buildQ3FinalRows(rawRows) {
  const isSubtotalRow = v => /^count \d+ \/ \d+$/i.test(String(v||"").trim());
  const pf = v => {
    if (v===null||v===undefined||v==="") return 0;
    let t = String(v).trim();
    if (!t) return 0;
    const neg = t.startsWith("(") && t.endsWith(")");
    t = t.replace(/[^0-9.\-]/g,"");
    if (!t) return 0;
    const x = parseFloat(t);
    return isNaN(x) ? 0 : (neg ? -Math.abs(x) : x);
  };
  const EPS = 0.005;
  const pick = (r, test) => { const k = Object.keys(r).find(k => test(k.toLowerCase())); return k===undefined ? undefined : r[k]; };
  const byEid = {};
  (rawRows||[]).forEach(r => {
    const eidRaw = String(r["Enterprise ID"]||"").trim();
    const eid = eidRaw.toUpperCase();
    if (!eid || isSubtotalRow(eidRaw)) return;
    const csmRaw = String(r["CSM Name"]||"").trim();
    if (!csmRaw || isSubtotalRow(csmRaw) || /TOTAL$/i.test(csmRaw) || /TOTAL$/i.test(String(r["CSM Coach"]||"").trim())) return;
    const boq = pf(pick(r, k=>k.includes("beginning")));
    const eoq = pf(pick(r, k=>k.includes("end of quarter")));
    const account = String(r["Account Name"]||"").trim();
    if (!byEid[eid]) byEid[eid] = {csmRaw, account:"", lines:[]};
    if (!byEid[eid].account && account) byEid[eid].account = account;
    const d = eoq - boq;
    const isAdj = eid.startsWith("ADJ-");
    const kind = isAdj ? "Adjustment" : (boq<=EPS && eoq>EPS) ? "New" : (boq>EPS && eoq<=EPS) ? "Cancelled" : d>EPS ? "Increase" : d<-EPS ? "Decrease" : "No change";
    byEid[eid].lines.push({l2:String(r["L2"]||"").trim(), l3:String(r["L3"]||"").trim(), boq, eoq, net:d, kind});
  });
  const rows = [];
  Object.entries(byEid).forEach(([eid,g]) => {
    const boq = g.lines.reduce((t,l)=>t+l.boq,0);
    const eoq = g.lines.reduce((t,l)=>t+l.eoq,0);
    const net = eoq - boq;
    let status;
    if (eid.startsWith("ADJ-")) status = "Adjustment"; // reconciling line so the CSM's beginning ties to the Domo Summary — not a real account
    else if (boq<=EPS && eoq>EPS) status = "Added";
    else if (boq>EPS && eoq<=EPS) status = "Cancelled";
    else if (net>EPS) status = "Increase";
    else if (net<-EPS) status = "Decrease";
    else status = "No Change";
    rows.push({
      csm: normalizeSFCsmName(g.csmRaw), eid, account: g.account || "(no name on report)",
      boq: Math.round(boq*100)/100, eoq: Math.round(eoq*100)/100, net: Math.round(net*100)/100,
      status,
      lines: g.lines.sort((a,b)=>a.net-b.net),
    });
  });
  return rows;
}

// The Keap I/D/C tab is account-level (one row per account, with "Month N Increase / Decrease / Cancel" columns),
// while the Current Quarter movement report is one row per CSM. Roll the account rows up to per-CSM rows in the
// movement report's format so the Monthly Breakout and the Current Quarter BoB tiles can use them unchanged.
// The tab doesn't have a column for every month/type (e.g. no Month 1 columns). For a month that is already
// COMPLETE (the next month has billing), any missing type is worked out from the account rows themselves:
// each account's revenue that month vs the month before (Month 1 vs Beginning of Quarter):
//   revenue went to $0            -> Cancel   (the whole prior amount)
//   revenue dropped but stayed >0 -> Decrease (the drop)
//   revenue rose                  -> Increase (the rise, new accounts included)
// so Increase + Decrease + Cancel always equals that month's change in revenue and ties to the Summary tab.
// The returned array carries .derived = the months that were worked out this way.
function buildKeapMovement(idcRows, summaryRows) {
  const rows = idcRows || [];
  const none = []; none.derived = [];
  if (rows.length === 0) return none;
  const clean = k => String(k).replace(/\u00a0/g," ").trim();
  const keys = Object.keys(rows[0]);
  // Already one row per CSM in the movement format? Pass straight through.
  if (!keys.some(k => /^enterprise id$/i.test(clean(k))) && keys.some(k => /^month\s*1\s*increase/i.test(clean(k)))) { const o = rows.slice(); o.derived = []; return o; }
  const num = v => { const n = parseFloat(String(v==null?"":v).replace(/[$,()]/g,"")); return isNaN(n) ? 0 : n; };
  const cols = [];      // movement columns the tab provides: [{key, m, type}]
  const revCols = {};   // revenue columns: month -> key
  keys.forEach(k => {
    const mv = clean(k).match(/^month\s*([123])\s*(increase|decrease|cancel)/i);
    if (mv) cols.push({key:k, m:+mv[1], type:mv[2].toLowerCase()});
    const rv = clean(k).match(/^month\s*([123])\s*revenue/i);
    if (rv) revCols[+rv[1]] = k;
  });
  const csmKey = keys.find(k => /^csm name$/i.test(clean(k))) || "CSM Name";
  const eidKey = keys.find(k => /^enterprise id$/i.test(clean(k))) || "Enterprise ID";
  const boqKey = keys.find(k => /^beginning of quarter/i.test(clean(k)));
  const coachByCsm = {};
  (summaryRows||[]).forEach(r => { const c = String(r["CSM Name"]||"").trim(); if (c) coachByCsm[normalizeSFCsmName(c)] = String(r["CSM Coach"]||"").trim(); });
  const agg = {}, accts = {};
  rows.forEach((r, idx) => {
    const raw = String(r[csmKey]||"").trim();
    if (!raw || /total/i.test(raw)) return;                       // GRAND TOTAL / subtotal rows
    const eid = String(r[eidKey]||"").trim();
    if (/^count\b/i.test(eid)) return;
    const key = normalizeSFCsmName(raw);
    if (!agg[key]) agg[key] = {raw, boq:0, v:{}, d:{}};
    if (boqKey) agg[key].boq += num(r[boqKey]);
    cols.forEach(c => { const f = "m"+c.m+c.type; agg[key].v[f] = (agg[key].v[f]||0) + Math.abs(num(r[c.key])); });
    const ak = key+"|"+(eid||("row"+idx));
    if (!accts[ak]) accts[ak] = {key, rev:[0,0,0,0]};
    if (boqKey) accts[ak].rev[0] += num(r[boqKey]);
    [1,2,3].forEach(m => { if (revCols[m]) accts[ak].rev[m] += num(r[revCols[m]]); });
  });
  // A month has "started" once any account billed something in it; month m is complete once month m+1 has started.
  const started = {};
  Object.values(accts).forEach(a => [1,2,3].forEach(m => { if (a.rev[m] > 0.005) started[m] = true; }));
  const EPS = 0.005, derived = [], has = (m,t) => cols.some(c => c.m===m && c.type===t);
  const deriveMonth = {};
  [1,2].forEach(m => { if (boqKey && revCols[m] && started[m+1]) deriveMonth[m] = ["increase","decrease","cancel"].filter(t => !has(m,t)); });
  Object.entries(deriveMonth).forEach(([ms, types]) => {
    const m = +ms; if (!types.length) return;
    derived.push(m);
    Object.values(accts).forEach(a => {
      const base = a.rev[m-1], cur = a.rev[m], g = agg[a.key];
      if (types.includes("increase") && cur > base+EPS) g.d["m"+m+"increase"] = (g.d["m"+m+"increase"]||0) + (cur-base);
      if (types.includes("decrease") && base > EPS && cur > EPS && cur < base-EPS) g.d["m"+m+"decrease"] = (g.d["m"+m+"decrease"]||0) + (base-cur);
      if (types.includes("cancel") && base > EPS && cur <= EPS) g.d["m"+m+"cancel"] = (g.d["m"+m+"cancel"]||0) + base;
    });
  });
  const out = Object.values(agg).map(g => {
    const o = {"CSM Coach": coachByCsm[normalizeSFCsmName(g.raw)]||"", "CSM Name": g.raw, "Beginning of Quarter Revenue": g.boq};
    [1,2,3].forEach(m => ["increase","decrease","cancel"].forEach(t => {
      const f = "m"+m+t, name = "Month "+m+" "+t.charAt(0).toUpperCase()+t.slice(1);
      const v = has(m,t) ? (g.v[f]||0) : (deriveMonth[m] && deriveMonth[m].includes(t)) ? (g.d[f]||0) : null;
      o[name] = v==null ? "" : (t==="increase" ? v : -v);          // Decrease / Cancel negative, like Domo
    }));
    return o;
  });
  out.derived = derived;
  return out;
}

// What does the Keap I/D/C tab actually contain? Used for a small status line on the Monthly Breakout so a missing
// column is visible instead of silently showing $0.
function describeKeapIdc(idcRows) {
  const rows = idcRows || [];
  const clean = k => String(k).replace(/\u00a0/g," ").trim();
  const headers = rows.length ? Object.keys(rows[0]).map(clean) : [];
  const cols = headers.filter(h => /^month\s*[123]\s*(increase|decrease|cancel)/i.test(h));
  return {rows: rows.length, cols, headers: headers.slice(0,16)};
}

function buildBillingBobRows(detailRows) {
  const isSubtotalRow = eid => /^Count \d+ \/ \d+$/.test(String(eid||"").trim());
  const lfSwap = raw => {
    const s = String(raw||"").trim();
    if (!s) return "";
    if (s.includes(",")) {
      const [last, first] = s.split(",", 2);
      return (first.trim()+" "+last.trim()).replace(/  +/g," ").trim();
    }
    return s;
  };
  const pf = v => {
    if (v===null||v===undefined||v==="") return null; // preserve blank vs zero
    let s = String(v).trim();
    if (!s) return null;
    const neg = s.startsWith("(") && s.endsWith(")");
    s = s.replace(/[^0-9.\-]/g,"");
    if (!s) return null;
    const x = parseFloat(s);
    return isNaN(x) ? null : (neg ? -Math.abs(x) : x);
  };

  // Parse + group by Enterprise ID
  const byEid = {}; // eid -> {csmRaw, account, lines: [{boq,m1,m2,m3}]}
  (detailRows||[]).forEach(r => {
    const eid = String(r["Enterprise ID"]||"").trim().toUpperCase();
    if (!eid || isSubtotalRow(eid)) return;
    const csmRaw = String(r["CSM Name"]||"").trim();
    if (!csmRaw || /^GRAND TOTAL$/i.test(csmRaw) || /TOTAL$/i.test(csmRaw)) return;
    const account = String(r["Account Name"]||"").trim();
    const line = {
      boq: pf(r["Beginning of Quarter"]),
      m1:  pf(r["Month 1 Revenue"]),
      m2:  pf(r["Month 2 Revenue"]),
      m3:  pf(r["Month 3 Revenue"]),
    };
    if (!byEid[eid]) byEid[eid] = {csmRaw, account, lines: []};
    byEid[eid].lines.push(line);
    if (!byEid[eid].account && account) byEid[eid].account = account;
  });

  const sum = (lines, key) => lines.reduce((s,l) => s + (l[key]||0), 0);
  const anyReal = (lines, key) => lines.some(l => l[key]!=null);

  // Start of a quarter: when NO account in the feed has Month 2 or Month 3 revenue yet, the only billing that
  // exists is Month 1 (still in progress). The confirmed/QTD figure below normally ignores Month 1, which made
  // "billed" read $0 for the first month of every quarter — in that case show Month 1 billed so far instead.
  // A month only counts as "started" once at least one account actually billed something in it. Some exports
  // fill future months with 0 for every account instead of leaving them blank — that must not be read as
  // "confirmed $0" (which turned the whole book into Lost).
  const allLines = Object.values(byEid).flatMap(g => g.lines);
  const started = k => allLines.some(l => l[k]!=null && l[k]>0);
  const s2 = started("m2"), s3 = started("m3");
  const monthOneOnly = !s2 && !s3;

  const rows = [];
  Object.entries(byEid).forEach(([eid, g]) => {
    const boq = sum(g.lines,"boq"), m1 = sum(g.lines,"m1"), m2 = sum(g.lines,"m2"), m3 = sum(g.lines,"m3");
    const m3Real = s3 && anyReal(g.lines,"m3"), m2Real = s2 && anyReal(g.lines,"m2");
    // In the first month of a quarter a $0 only means "not billed yet", never a confirmed cancel — so Month 1
    // counts as real only when something was actually billed; otherwise the account is paced at its beginning.
    const m1Real = monthOneOnly ? g.lines.some(l => l.m1!=null && l.m1>0) : anyReal(g.lines,"m1");
    // "Was this account brand new" has to be judged at the ACCOUNT level
    // (aggregate BoQ across every product line), not per individual line.
    // The old per-line check ("does any single line have both a BoQ and a
    // Month 1 value") wrongly called an account "new" whenever no single
    // line happened to show continuity — even if the account's TOTAL BoQ
    // was clearly nonzero, just split across lines (e.g. a $410 line that
    // existed at BoQ, and a separate new $0 line in Month 1 — neither line
    // alone has both, but the account obviously wasn't new). Confirmed
    // against the real detail file: this was misclassifying accounts with
    // real prior revenue as "Added".
    const stable = boq > 0;

    // A month is COMPLETE once the next month has started billing (Month 1 once Month 2 started, Month 2 once Month 3
    // started). Domo counts a blank in a completed month as $0, so an account with no billing in a completed month and
    // nothing billed since has cancelled — it must not be "paced" forward at its beginning amount (that hid every
    // cancel behind "No Change" while the Domo cancel total still showed them).
    // The month currently being billed (the latest one with any billing) is still OPEN: a blank or $0 there only means
    // "hasn't billed yet", never a cancel — the account is assumed to bill again at its last closed-month amount (paced).
    // An account is only a cancel when a CLOSED month (any month before the open one) ended at $0 after it had billed.
    const EPS0 = 0.005;
    const v1 = m1, v2 = m2, v3 = m3;
    let current, pacing, lastConfirmed;
    if (s3) {
      if (v3 > EPS0)      { current = v3; pacing = false; lastConfirmed = "Month 3"; }
      else if (v2 > EPS0) { current = v2; pacing = true;  lastConfirmed = "Month 2 (Month 3 not billed yet)"; }
      else                { current = 0;  pacing = false; lastConfirmed = "No billing in Month 2"; }
    } else if (s2) {
      if (v2 > EPS0)      { current = v2; pacing = false; lastConfirmed = "Month 2"; }
      else if (v1 > EPS0) { current = v1; pacing = true;  lastConfirmed = "Month 1 (Month 2 not billed yet)"; }
      else                { current = 0;  pacing = false; lastConfirmed = "No billing in Month 1"; }
    } else if (m1Real) { current = m1; pacing = true; lastConfirmed = "Month 1"; }
    else { current = boq; pacing = true; lastConfirmed = "Beginning of Quarter"; }

    // Compare to the cent: summing lines in different orders leaves float noise (e.g. 759.42 vs 759.4200000001)
    // that used to create phantom Increase/Decrease accounts worth $0.00.
    const EPS = 0.005;
    // A brand-new account (nothing at beginning of quarter) joins the book the first month it bills: that first billed
    // amount is added to the beginning-of-quarter total as its own baseline, so it doesn't inflate retention. Any later
    // change is measured against that baseline as a normal increase / decrease / cancel.
    let boqAdj = boq, addedMonth = 0;
    if (!stable) {
      const firstM = m1>EPS ? 1 : m2>EPS ? 2 : m3>EPS ? 3 : 0;
      if (firstM) { addedMonth = firstM; boqAdj = [m1,m2,m3][firstM-1]; lastConfirmed = "New account — added Month "+firstM+" · "+lastConfirmed; }
    }
    let status;
    if (addedMonth) {
      if (Math.abs(current)<EPS) status = "Lost";
      else if (current>boqAdj+EPS) status = "Increase";
      else if (current<boqAdj-EPS) status = "Decrease";
      else status = "Added";
    }
    else if (!stable && current>EPS) status = "Added";
    else if (boq>EPS && Math.abs(current)<EPS) status = "Lost";
    else if (current>boq+EPS) status = "Increase";
    else if (current<boq-EPS) status = "Decrease";
    else status = "No Change";

    // QTD (confirmed-only) figure — matches the source file's own retention
    // math exactly: raw latest-period sum, blanks treated as $0, no pacing
    // carry-forward. This is what "actual QTD retention" should be built on.
    const qtdCurrent = m2Real ? m2 : (m3Real ? m3 : (monthOneOnly && m1Real ? m1 : 0));

    const csm = normalizeSFCsmName ? normalizeSFCsmName(g.csmRaw) : (norm(lfSwap(g.csmRaw))||lfSwap(g.csmRaw));
    rows.push({
      csm, eid, account: g.account,
      boq: Math.round(boqAdj*100)/100, boqOrig: Math.round(boq*100)/100, addedMonth,
      current: Math.round(current*100)/100,
      qtdCurrent: Math.round(qtdCurrent*100)/100,
      status, pacing, lastConfirmed, monthOneOnly,
      m1: anyReal(g.lines,"m1") ? Math.round(m1*100)/100 : null,
      m2: anyReal(g.lines,"m2") ? Math.round(m2*100)/100 : null,
      m3: anyReal(g.lines,"m3") ? Math.round(m3*100)/100 : null,
      s2, s3,
    });
  });
  return rows;
}

// ── Domo retention (source of truth) ────────────────────────────────────────────────────────────────
// The Domo summary report defines the retention the team goes by: Month 1 retention is Domo's own per-CSM figure (weighted by
// beginning-of-quarter), and Month 2 / Month 3 retention are that month's revenue divided by MONTH 1 revenue (confirmed against
// every coach total in the report). "Current" retention is the last CLOSED month: Month 2 once Month 3 has started billing,
// Month 1 once Month 2 has, and Month 1 (in progress) before that.
function parseDomoSummaryRows(raw) {
  const pf = v => { const n = parseFloat(String(v??"").replace(/[$,%]/g,"")); return isNaN(n) ? null : n; };
  const swap = r => { const t = String(r||"").trim(); if (!t.includes(",")) return t; const [l,f] = t.split(",",2); return (f.trim()+" "+l.trim()).replace(/  +/g," ").trim(); };
  const out = [];
  (raw||[]).forEach(r => {
    const nm = String(r["CSM Name"]||"").trim();
    if (!nm) return; // coach subtotal / grand total rows have no CSM name
    const boq = pf(r["Beginning of Quarter"]) || 0;
    const m1 = pf(r["Month 1"]), m2 = pf(r["Month 2 Revenue"]), m3 = pf(r["Month 3 Revenue"]);
    let r1 = pf(r["Month 1 Retention %"]);
    if (r1!=null) { const exp = (m1!=null && boq>0) ? m1/boq : null; const asPct = String(r["Month 1 Retention %"]).includes("%"); r1 = asPct ? r1/100 : (exp==null ? (r1>3?r1/100:r1) : (Math.abs(r1-exp) <= Math.abs(r1/100-exp) ? r1 : r1/100)); }
    out.push({csm: norm(swap(nm)) || swap(nm), boq, m1, m2, m3, r1});
  });
  return out;
}
function domoRetention(rows) {
  if (!rows || rows.length===0) return null;
  const sum = k => rows.reduce((t,r)=>t+(r[k]||0),0);
  const boq = sum("boq"), m1 = sum("m1"), m2 = sum("m2"), m3 = sum("m3");
  // The month currently being billed is the latest one that has billed anything (org-wide, like the source report).
  const open = m3>0 ? 3 : (m2>0 ? 2 : 1);
  const closed = open===3 ? 2 : 1;
  if (closed===2) {
    if (m1<=0) return null;
    return {ret: m2/m1, month: 2, rev: m2, base: m1, baseLabel: "Month 1", boq, open};
  }
  const w = rows.filter(r=>r.r1!=null && r.boq>0);
  const wb = w.reduce((t,r)=>t+r.boq,0);
  if (wb<=0) return null;
  return {ret: w.reduce((t,r)=>t+r.r1*r.boq,0)/wb, month: 1, rev: m1, base: boq, baseLabel: "beginning of quarter", boq, open};
}

function summarizeBillingBobByCsm(billingRows) {
  const byCsm = {};
  (billingRows||[]).forEach(r => {
    if (!r.csm) return;
    if (!byCsm[r.csm]) byCsm[r.csm] = {
      boq:0, current:0, qtdCurrent:0, accts:0,
      increaseCount:0, decreaseCount:0, cancelledCount:0, addedCount:0,
      pacingCount:0, pacingDollars:0,
    };
    const g = byCsm[r.csm];
    g.boq += r.boq; g.current += r.current; g.qtdCurrent += r.qtdCurrent; g.accts++;
    if (r.status==="Increase") g.increaseCount++;
    if (r.status==="Decrease") g.decreaseCount++;
    if (r.status==="Lost") g.cancelledCount++;
    if (r.status==="Added") g.addedCount++;
    if (r.pacing) { g.pacingCount++; g.pacingDollars += r.current; }
  });
  Object.values(byCsm).forEach(g => {
    g.net = g.current - g.boq;
    g.qtdRet = g.boq>0 ? g.qtdCurrent/g.boq : null;   // confirmed-only, matches source file exactly
    g.pacedRet = g.boq>0 ? g.current/g.boq : null;    // includes carry-forward assumption
  });
  return byCsm;
}

// ── Accounts with No Activity ────────────────────────────────────────────
// Company-wide export (validated: 1,363 total rows, 61 of our 125 distinct
// owners are on our roster) — filtered down to our team the same way every
// other CER/FI source on this page already is. "CSM Coach Name" in the raw
// export is sparse (mostly blank), so coach is derived via ROSTER lookup on
// the owner instead of trusting that column directly.
function mapNoActivity(rows) {
  return (rows||[]).map(r => {
    const owner = String(r["Onboarding Form Owner"]||"").trim();
    if (!owner || !isValidCSM(owner)) return null;
    const csm = norm(owner) || owner;
    const info = lk(csm);
    const days = parseFloat(String(r["Days Since Last Call"]||"").replace(/[^0-9.\-]/g,""));
    return {
      csm, coach: info ? info.c : null,
      account: String(r["Account"]||"").trim(),
      eid: String(r["Enterprise ID"]||"").trim().toUpperCase(),
      cerNumber: String(r["Client Engagement Roadmap: Onboarding Form ID"]||"").trim(),
      status: String(r["Status"]||"").trim(),
      daysSinceLastCall: isNaN(days) ? null : days,
      formAgingDays: parseFloat(String(r["Form Aging (Days)"]||"").replace(/[^0-9.\-]/g,"")) || null,
      cadenceStage: String(r["CER Cadence"]||"").trim(),
      lastOutcome: String(r["Final"]||"").trim(),
    };
  }).filter(r => r && r.account && r.daysSinceLastCall!=null && r.daysSinceLastCall>0);
}

// ── "Did I win yesterday?" — cadence daily map ──────────────────────────
// One pass over cadenceFull builds {csm: {dayKey: {total, completed, items}}}
// so per-CSM yesterday/streak lookups are cheap map reads instead of
// re-filtering the full touchpoint export on every check. Skipped counts
// against a day (same as Removed being excluded entirely) — a skip means
// the work didn't happen as planned, consistent with how skipped cadences
// are already flagged as a red signal everywhere else in this app.
function buildCadenceDailyMap(cadenceFull) {
  const map = {};
  (cadenceFull||[]).forEach(r => {
    const rawAssigned = String(r["Cadence Member: Assigned"]||"").trim();
    if (!rawAssigned) return;
    const csm = norm(rawAssigned) || rawAssigned;
    const due = new Date(r["Due Date/Time"]);
    if (isNaN(due)) return;
    const status = String(r["Status"]||"").trim();
    if (status!=="Completed" && status!=="Open" && status!=="Skipped") return;
    const dayKey = due.getFullYear()+"-"+String(due.getMonth()+1).padStart(2,"0")+"-"+String(due.getDate()).padStart(2,"0");
    if (!map[csm]) map[csm] = {};
    if (!map[csm][dayKey]) map[csm][dayKey] = {total:0, completed:0, items:[]};
    const day = map[csm][dayKey];
    day.total++;
    if (status==="Completed") day.completed++;
    else day.items.push({
      account: String(r["Cadence Member: Account"]||"").trim(),
      touchpoint: String(r["Touchpoint: Touchpoint Name"]||"").trim(),
      status,
    });
  });
  return map;
}
function dayKeyOffset(daysAgo) {
  const d = new Date(); d.setDate(d.getDate()-daysAgo);
  return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
}
// Result for exactly one day: hasData false means nothing was due that day
// (weekends, etc.) — neither a win nor a loss, just nothing to report.
function getCadenceDayResult(csmName, dailyMap, dayKey) {
  const day = (dailyMap[csmName]||{})[dayKey];
  if (!day || day.total===0) return {hasData:false, win:true, total:0, completed:0, items:[]};
  return {hasData:true, win: day.items.length===0, total:day.total, completed:day.completed, items:day.items};
}
// Consecutive fully-completed days walking backward from yesterday. A day
// with no touchpoints due doesn't break the streak or add to it — it's
// simply skipped, since there was nothing to win or lose that day.
function getCadenceStreak(csmName, dailyMap, maxDaysBack=90) {
  let streak = 0;
  for (let i=1; i<=maxDaysBack; i++) {
    const day = (dailyMap[csmName]||{})[dayKeyOffset(i)];
    if (!day || day.total===0) continue;
    if (day.items.length===0) streak++;
    else break;
  }
  return streak;
}

function buildAccountCoverageByCsm(billingBobRows, cadenceFull, cerAssigned) {
  // Book of business — keyed by Enterprise ID, not account name. EID is
  // always unique per real account (that's exactly what "Accounts Assigned"
  // counts elsewhere); account name is not — two different real accounts
  // can normalize to the same string ("ABC Plumbing" vs "ABC Plumbing Inc"
  // both -> "abc plumbing"), and some names normalize to an empty string
  // entirely ("LLC" alone). Either way, keying by name silently undercounts
  // the book relative to Accounts Assigned. Keying by EID makes that
  // impossible — bobAccts is now guaranteed to equal active+reactive.
  //
  // In Cadence / Open Onboarding / Active must all be computed on the SAME
  // basis — book-matched EIDs — not a mix of "raw cadence account names"
  // and "book-matched accounts". Mixing bases is what made Active (a
  // book-matched union) look smaller than In Cadence (an unrestricted raw
  // count) even though every book-matched cadence account is by definition
  // also in the union — the two numbers just weren't counting the same
  // population. Every count below is now "accounts in the book that also
  // show up in cadence/CER by name".
  const bob = {};              // csm -> Set of EIDs
  const acctNameToEid = {};    // csm -> {normalizedAccountName -> Set of EIDs}
  const cadenceEids = {};      // csm -> Set of book EIDs matched via cadence
  const onboardingEids = {};   // csm -> Set of book EIDs matched via open CER

  (billingBobRows||[]).forEach(r => {
    if (!r.csm || !r.eid) return;
    (bob[r.csm] = bob[r.csm]||new Set()).add(r.eid);
    const key = normAcctName(r.account) || String(r.account||"").toLowerCase().trim();
    if (!key) return;
    if (!acctNameToEid[r.csm]) acctNameToEid[r.csm] = {};
    (acctNameToEid[r.csm][key] = acctNameToEid[r.csm][key]||new Set()).add(r.eid);
  });

  const matchEids = (csm, accountRaw) => {
    const key = normAcctName(accountRaw) || String(accountRaw||"").toLowerCase().trim();
    if (!key) return null;
    return (acctNameToEid[csm]||{})[key] || null; // null if the name didn't match anything in this CSM's book
  };

  (cadenceFull||[]).forEach(r => {
    const raw = String(r["Cadence Member: Assigned"]||"").trim();
    const account = String(r["Cadence Member: Account"]||"").trim();
    if (!raw || !account) return;
    if (!isValidCSM(raw)) return;
    const csm = norm(raw) || raw;
    // Match by Enterprise ID directly when the export carries one — far
    // more reliable than account-name matching, which silently drops any
    // account whose name spelling differs even slightly between the
    // cadence export and the billing book (confirmed as a real, undercounting
    // issue — Anthony Yen's Active count was well below even his CER count
    // alone, meaning name mismatches were dropping matches on both sides).
    // Falls back to the original name match if no EID field is present.
    const rawEid = String(r["Enterprise ID"]||r["Cadence Member: Enterprise ID"]||"").trim().toUpperCase();
    let eids;
    if (rawEid && (bob[csm]||new Set()).has(rawEid)) {
      eids = new Set([rawEid]);
    } else {
      eids = matchEids(csm, account);
    }
    if (!eids) return;
    if (!cadenceEids[csm]) cadenceEids[csm] = new Set();
    eids.forEach(eid => cadenceEids[csm].add(eid));
  });

  (cerAssigned||[]).forEach(r => {
    const status = String(r["Status"]||"").trim();
    // Match the CER tab's own definition of "In Progress" exactly (see
    // getStatus in CERView) — a literal "In Progress" status, not "anything
    // that isn't Completed". That broader rule was also counting "New"
    // (not-yet-started) roadmaps toward Open Onboarding, which overstated
    // it relative to what the CER tab itself calls "in progress".
    if (status !== "In Progress") return;
    const raw = String(r["Client Engagement Roadmap: Owner Name"]||r["Owner Name"]||"").trim();
    const account = String(r["Account"]||"").trim();
    if (!raw || !account) return;
    if (!isValidCSM(raw)) return;
    const csm = norm(raw) || raw;
    // Same EID-first matching as cadence above — this export carries a real
    // "Enterprise ID" column (confirmed directly against the live sheet).
    const rawEid = String(r["Enterprise ID"]||"").trim().toUpperCase();
    let eids;
    if (rawEid && (bob[csm]||new Set()).has(rawEid)) {
      eids = new Set([rawEid]);
    } else {
      eids = matchEids(csm, account);
    }
    if (!eids) return;
    if (!onboardingEids[csm]) onboardingEids[csm] = new Set();
    eids.forEach(eid => onboardingEids[csm].add(eid));
  });

  const allCsms = new Set(Object.keys(bob));
  const result = {};
  allCsms.forEach(csm => {
    const bobEids = bob[csm] || new Set();
    const cadSet = cadenceEids[csm] || new Set();
    const cerSet = onboardingEids[csm] || new Set();
    // Active is a guaranteed subset of the book — reactiveAccts is the
    // complement, so bobAccts = activeAccts + reactiveAccts always holds.
    const activeAccts = [...bobEids].filter(eid => cadSet.has(eid) || cerSet.has(eid)).length;
    result[csm] = {
      bobAccts: bobEids.size,
      cadenceAccts: cadSet.size,
      onboardingAccts: cerSet.size,
      activeAccts,
      reactiveAccts: bobEids.size - activeAccts,
    };
  });
  return result;
}



// An FI is flagged urgent if it's been sitting in its Current Function longer
// than its threshold — OR if it's in a function that's ALWAYS urgent
// regardless of aging (Unengaged: an unengaged client is a fire the moment
// it's noticed, not after N days).
// "Launch" doesn't appear anywhere in the current data, but the threshold is
// wired in now so it's ready the moment that function shows up.
const FI_SLA_DAYS = { "Review": 2, "Launch": 1, "Voice of the Client": 2 }; // Consultation superseded by fiConsultationStatus (MC Activation Call date), not a flat day count
const FI_ALWAYS_URGENT_FUNCTIONS = new Set(["Unengaged"]);

// Website FIs specifically carry a real "Design Review" date field — a much
// more precise signal than the generic aging threshold for this one
// combination (Website FI + Current Function "Review"). A blank date or a
// date that's already passed means nobody has a design call locked in and
// it needs attention now; a future date means a review call is already
// scheduled and it's fine to wait. This check supersedes FI_SLA_DAYS for
// this specific combination — it does not apply to Social FIs, or to
// Website FIs in any function other than "Review".
function fiDesignReviewStatus(r) {
  if (r.fiType !== "Website FI" || r.func !== "Review") return null;
  if (!r.designReview) return "needs_attention";
  const todayMidnight = new Date(); todayMidnight.setHours(0,0,0,0);
  const tomorrowMidnight = new Date(todayMidnight); tomorrowMidnight.setDate(tomorrowMidnight.getDate()+1);
  if (r.designReview < todayMidnight) return "needs_attention";
  if (r.designReview < tomorrowMidnight) return "due_today";
  return "scheduled";
}

// Consultation has a real scheduled-call date — a much more precise
// signal than a flat day-count. The relevant date can live on either
// "Onboarding Form: Activation Call 1" or "Onboarding Form: Kickoff Call"
// — confirmed against the real export that these are effectively mutually
// exclusive per row (an account has one or the other, essentially never
// both), so whichever is actually populated is the one that matters. Past
// SLA means either neither is scheduled at all, or more than a genuine 24
// hours (not just "past midnight" like Design Review — these fields carry
// a real time of day, so the comparison has to be an exact timestamp, not
// a date-only one) since the scheduled call time. A call still in the
// future is never urgent by this rule, no matter how long the FI has
// otherwise been aging — the call hasn't happened yet, so there's
// nothing overdue.
function fiConsultationStatus(r) {
  if (r.func !== "Consultation") return null;
  const scheduledCall = r.mcActivationCall || r.kickoffCall;
  if (!scheduledCall) return "needs_attention";
  const cutoff = new Date(scheduledCall.getTime() + 24*60*60*1000);
  return new Date() > cutoff ? "needs_attention" : "scheduled";
}

// Voice of the Client keeps its own short SLA threshold (2d). This is a
// separate, later-stage escalation: if a Social or Website FI has sat in
// Consultation or Voice of the Client for over 30 days, standard automated
// follow-up has clearly not resolved it — worth a direct, manual outreach
// to the account rather than just another automated nudge. "Admin rights"
// was also named as a third case, but there's no such value in the actual
// Current Function field (confirmed against the live export: Consultation,
// Voice of the Client, Review, Launch, Unengaged) — it may describe a
// reason an account is stuck rather than a function itself, which this
// data doesn't capture, so it can't be detected here.
const FI_QUERY_FUNCTIONS = new Set(["Consultation", "Voice of the Client"]);
const FI_QUERY_AGING_DAYS = 30;
function fiNeedsQuery(r) {
  return (r.fiType === "Social FI" || r.fiType === "Website FI")
    && FI_QUERY_FUNCTIONS.has(r.func)
    && r.aging > FI_QUERY_AGING_DAYS;
}

// Any FI over this many total days old is urgent regardless of function or
// type — a blanket ceiling on top of the function-specific rules below,
// not a replacement for them. An FI could pass its function's own SLA
// check (e.g. a Website FI in Review with a future Design Review date) and
// still trip this if it's simply been open too long overall.
const FI_TOTAL_AGING_URGENT_DAYS = 30;

function fiIsUrgent(r) {
  if (FI_ALWAYS_URGENT_FUNCTIONS.has(r.func)) return true;
  // Website FI in Review and Consultation both have a real, precise
  // scheduled-date signal (Design Review / MC Activation Call) that's more
  // authoritative than the blanket total-aging rule below. A future date
  // means the next step is already booked and this is NOT urgent, full
  // stop — regardless of how long the FI has existed overall. Only
  // functions without one of these specific date signals fall through to
  // the blanket check.
  const designStatus = fiDesignReviewStatus(r);
  if (designStatus) return designStatus === "needs_attention";
  const consultStatus = fiConsultationStatus(r);
  if (consultStatus) return consultStatus === "needs_attention";
  if (r.totalAging > FI_TOTAL_AGING_URGENT_DAYS) return true;
  const threshold = FI_SLA_DAYS[r.func];
  return threshold != null && r.aging > threshold;
}

// Human-readable "why is this urgent" — same priority order as fiIsUrgent
// above, kept as one shared source so the banner and the main table never
// drift out of sync with each other. Returns "" for a non-urgent row.
function fiUrgentReason(r) {
  const f1 = n => Number(n||0).toFixed(1);
  if (FI_ALWAYS_URGENT_FUNCTIONS.has(r.func)) return "Unengaged";
  const designStatus = fiDesignReviewStatus(r);
  if (designStatus) return designStatus==="needs_attention" ? (r.designReview ? "Design review passed "+r.designReview.toLocaleDateString("en-US",{month:"short",day:"numeric"}) : "No design review scheduled") : "";
  const consultStatus = fiConsultationStatus(r);
  if (consultStatus) return consultStatus==="needs_attention" ? ((r.mcActivationCall||r.kickoffCall) ? (r.mcActivationCall?"Activation call":"Kickoff call")+" passed "+(r.mcActivationCall||r.kickoffCall).toLocaleDateString("en-US",{month:"short",day:"numeric"}) : "No call scheduled") : "";
  if (r.totalAging > FI_TOTAL_AGING_URGENT_DAYS) return f1(r.totalAging)+"d total aging";
  const threshold = FI_SLA_DAYS[r.func];
  if (threshold != null && r.aging > threshold) return f1(r.aging)+"d in function (over "+threshold+"d)";
  return "";
}

function FulfillmentView({filterCoach="", filterCSM="", managerCoaches=null, rows}) {
  const dataRows = rows || [];
  const [sortCol, setSortCol] = React.useState("fiOwner");
  const [sortDir, setSortDir] = React.useState("asc");
  const [typeFilter, setTypeFilter] = React.useState(""); // "" | "Social FI" | "Website FI"
  const [funcFilter, setFuncFilter] = React.useState(""); // "" | a Current Function value, scoped to typeFilter
  const [urgentOnly, setUrgentOnly] = React.useState(false);

  if (dataRows.length === 0) return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{background:"#fff",borderRadius:12,textAlign:"center",padding:"40px 20px",color:"#808080",boxShadow:"0 1px 4px rgba(41,53,93,.07)"}}>
        <div style={{fontSize:32,marginBottom:12}}>📋</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Fulfillment Items — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the "FIs Needing Action" sheet is populated and published to populate this view.</div>
      </div>
    </div>
  );

  const onSelectType = v => { setTypeFilter(v); setFuncFilter(""); }; // changing type invalidates any function picked under the old type

  const unmappedCoaches = [...new Set(dataRows.map(r=>r.coach))].filter(c=>!FI_COACH_EMAIL_MAP[c]);

  // Functions available within whatever type is currently selected (or all
  // types, if "All" is active) — this is what populates the function dropdown.
  const availableFunctions = [...new Set(
    dataRows.filter(r => !typeFilter || r.fiType===typeFilter).map(r=>r.func)
  )].sort();

  // "Onboarding Form: CSM Coach Name" on each FI row reflects whoever
  // coached that specific onboarding form historically — it goes stale if
  // the CSM later moves teams, so an older FI can carry a different
  // coach's name than the CSM's real, current team. Look up the CSM's
  // actual current coach from the roster instead; that's always accurate.
  // Only fall back to the row's own (possibly stale) coach field if the
  // CSM genuinely isn't in the roster at all.
  //
  // lk() does a direct, case-insensitive roster lookup — it does NOT
  // resolve name aliases the way norm() does. A raw FI row can carry an
  // aliased spelling (e.g. "Juan Sanchez Sanchez" where the roster's
  // canonical form is "Juan Sanchez"), so every comparison below runs the
  // raw name through norm() first — same pattern already used correctly
  // in MyDashboard's own FI scoping.
  const trueCoachEmail = r => {
    const info = lk(norm(r.fiOwner)||r.fiOwner) || lk(norm(r.ofOwner)||r.ofOwner);
    if (info) return info.c;
    return FI_COACH_EMAIL_MAP[r.coach] || null;
  };
  const matchesCSM = (r, filterCSMVal) => {
    if (!filterCSMVal) return true;
    const fiOwnerNorm = norm(r.fiOwner)||r.fiOwner, ofOwnerNorm = norm(r.ofOwner)||r.ofOwner;
    return fiOwnerNorm===filterCSMVal || ofOwnerNorm===filterCSMVal;
  };

  const scoped = dataRows.filter(r => {
    const coachEmail = trueCoachEmail(r);
    if (managerCoaches && !managerCoaches.includes(coachEmail)) return false;
    if (filterCoach && coachEmail !== filterCoach) return false;
    if (!matchesCSM(r, filterCSM)) return false;
    if (typeFilter && r.fiType !== typeFilter) return false;
    if (funcFilter && r.func !== funcFilter) return false;
    if (urgentOnly && !fiIsUrgent(r)) return false;
    return true;
  });

  const urgentItems = [...scoped].filter(fiIsUrgent).sort((a,b)=>{
    // Always-urgent functions (Unengaged) first, then worst-aging first
    const aAlways = FI_ALWAYS_URGENT_FUNCTIONS.has(a.func), bAlways = FI_ALWAYS_URGENT_FUNCTIONS.has(b.func);
    if (aAlways !== bAlways) return aAlways ? -1 : 1;
    return b.aging - a.aging;
  });

  // Website FI Design Review breakdown — always shown regardless of the
  // typeFilter/funcFilter dropdowns above, since this is its own dedicated
  // callout. Still respects coach/CSM scoping, same as everything else.
  const inScope = r => {
    const coachEmail = trueCoachEmail(r);
    if (managerCoaches && !managerCoaches.includes(coachEmail)) return false;
    if (filterCoach && coachEmail !== filterCoach) return false;
    if (!matchesCSM(r, filterCSM)) return false;
    return true;
  };
  const websiteReviewItems = dataRows.filter(r => inScope(r) && r.fiType==="Website FI" && r.func==="Review");
  const designNeedsAttention = websiteReviewItems.filter(r => fiDesignReviewStatus(r)==="needs_attention")
    .sort((a,b) => {
      const aNoDate = !a.designReview, bNoDate = !b.designReview;
      if (aNoDate !== bNoDate) return aNoDate ? -1 : 1; // no date at all is worse than a passed date
      if (a.designReview && b.designReview) return a.designReview - b.designReview; // oldest passed date first
      return 0;
    });
  const designDueToday = websiteReviewItems.filter(r => fiDesignReviewStatus(r)==="due_today");
  const designScheduled = websiteReviewItems.filter(r => fiDesignReviewStatus(r)==="scheduled")
    .sort((a,b) => a.designReview - b.designReview); // soonest upcoming first

  const queryWorthyItems = dataRows.filter(r => inScope(r) && fiNeedsQuery(r))
    .sort((a,b) => b.aging - a.aging); // longest stuck first

  const onSort = col => { if (sortCol===col) setSortDir(d=>d==="asc"?"desc":"asc"); else { setSortCol(col); setSortDir("asc"); } };

  const sorted = [...scoped].sort((a,b) => {
    const av = a[sortCol], bv = b[sortCol];
    let cmp;
    if (typeof av === "number") cmp = av - bv;
    else cmp = String(av||"").toLowerCase().localeCompare(String(bv||"").toLowerCase());
    if (cmp === 0 && sortCol === "fiOwner") cmp = String(a.ofOwner||"").toLowerCase().localeCompare(String(b.ofOwner||"").toLowerCase());
    return sortDir==="asc" ? cmp : -cmp;
  });

  const total = scoped.length;
  const social = scoped.filter(r=>r.fiType==="Social FI").length;
  const website = scoped.filter(r=>r.fiType==="Website FI").length;
  const avgAging = total ? (scoped.reduce((s,r)=>s+r.aging,0)/total) : 0;

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap",cursor:"pointer",userSelect:"none"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
  };
  const sortArrow = col => sortCol===col ? (sortDir==="asc"?" ↑":" ↓") : "";
  const fmt1 = n => Number(n||0).toFixed(1);

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:4}}>📋 Fulfillment Items</div>
      <div style={{fontSize:13,color:"#808080",marginBottom:14}}>Live — refreshes automatically from the "FIs Needing Action" sheet</div>

      <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:10,marginBottom:14}}>
        {[
          {l:"Total FIs",   v:total, sub:"in current scope", col:"#29355D"},
          {l:"🚨 Urgent",   v:urgentItems.length, sub:total?Math.round(urgentItems.length/total*100)+"% of scope":"—", col:"#dc2626"},
          {l:"Social FI",   v:social, sub:total?Math.round(social/total*100)+"% of total":"—", col:"#d97706"},
          {l:"Website FI",  v:website, sub:total?Math.round(website/total*100)+"% of total":"—", col:"#2a78d6"},
          {l:"Avg Function Aging", v:fmt1(avgAging)+"d", sub:"days in current function", col:"#7c3aed"},
        ].map(t=>(
          <div key={t.l} style={S.tile}>
            <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:22,fontWeight:700,color:t.col,lineHeight:1,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:11,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap",alignItems:"center"}}>
        {[["","All"],["Social FI","Social FI"],["Website FI","Website FI"]].map(([v,l])=>(
          <button key={v} onClick={()=>onSelectType(v)}
            style={{padding:"4px 12px",borderRadius:20,fontSize:12,fontWeight:500,cursor:"pointer",
              border:"0.5px solid "+(typeFilter===v?"#29355D":"rgba(41,53,93,.2)"),
              background:typeFilter===v?"#29355D":"#fff",color:typeFilter===v?"#fff":"#808080"}}>
            {l}
          </button>
        ))}
        {typeFilter && (
          <select value={funcFilter} onChange={e=>setFuncFilter(e.target.value)}
            style={{padding:"4px 10px",borderRadius:20,fontSize:12,fontWeight:500,cursor:"pointer",
              border:"0.5px solid #29355D",background:"#fff",color:"#29355D"}}>
            <option value="">All functions ({typeFilter})</option>
            {availableFunctions.map(f => <option key={f} value={f}>{f}</option>)}
          </select>
        )}
        <button onClick={()=>setUrgentOnly(u=>!u)}
          style={{padding:"4px 12px",borderRadius:20,fontSize:12,fontWeight:600,cursor:"pointer",
            border:"0.5px solid "+(urgentOnly?"#dc2626":"rgba(220,38,38,.3)"),
            background:urgentOnly?"#dc2626":"#fff",color:urgentOnly?"#fff":"#dc2626"}}>
          🚨 Urgent only
        </button>
      </div>

      {urgentItems.length>0 && (
        <div style={{background:"rgba(220,38,38,.06)",border:"0.5px solid rgba(220,38,38,.35)",borderRadius:12,padding:"16px 20px",marginBottom:14}}>
          <div style={{fontSize:14,fontWeight:700,color:"#7f1d1d",marginBottom:4}}>🚨 Danger, Will Robinson — {urgentItems.length} Fulfillment Item{urgentItems.length===1?"":"s"} need attention</div>
          <div style={{fontSize:12,color:"#991b1b",marginBottom:12}}>
            Any FI over {FI_TOTAL_AGING_URGENT_DAYS}d total aging is always urgent · Unengaged is always urgent · Website FI in Review with no future Design Review date is always urgent · Consultation past due 24h+ after the MC Activation Call (or no call scheduled) · Voice of the Client &gt; {FI_SLA_DAYS["Voice of the Client"]}d · Launch &gt; {FI_SLA_DAYS["Launch"]}d
          </div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(260px,1fr))",gap:8}}>
            {urgentItems.slice(0,12).map(r=>(
              <div key={r.fiNum} style={{background:"#fff",borderRadius:8,padding:"8px 12px",borderLeft:"3px solid #dc2626"}}>
                <div style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{r.account}</div>
                <div style={{fontSize:11,color:"#808080"}}>{r.fiOwner} · {r.func}</div>
                <div style={{fontSize:11,fontWeight:600,color:"#dc2626"}}>{fiUrgentReason(r)}</div>
              </div>
            ))}
          </div>
          {urgentItems.length>12 && <div style={{fontSize:11,color:"#991b1b",marginTop:8}}>+{urgentItems.length-12} more — check "🚨 Urgent only" below to see the full list.</div>}
        </div>
      )}

      {websiteReviewItems.length>0 && (
        <div style={S.card}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:4}}>
            <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>🎨 Website FI Design Reviews</div>
            <button onClick={()=>{
              const allRows = [
                ...designNeedsAttention.map(r=>({...r, bucket:"Needs attention"})),
                ...designDueToday.map(r=>({...r, bucket:"Due today"})),
                ...designScheduled.map(r=>({...r, bucket:"Good for now"})),
              ];
              if (!allRows.length) return;
              const headers = ["Status","Account","FI Owner","Design Review Date","FI Number"];
              const csvRows = allRows.map(r => [
                r.bucket, r.account, r.fiOwner,
                r.designReview ? r.designReview.toLocaleDateString("en-US") : "No date scheduled",
                r.fiNum,
              ]);
              const csv = [headers, ...csvRows].map(row => row.map(v=>{
                const s = String(v??"").replace(/"/g,'""');
                return s.includes(",")||s.includes('"') ? '"'+s+'"' : s;
              }).join(",")).join("\n");
              const a = document.createElement("a");
              a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
              a.download = "website-fi-design-reviews-"+new Date().toISOString().slice(0,10)+".csv";
              a.click();
            }}
              style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#29355D",fontSize:13,fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}>
              ⬇ Export CSV ({websiteReviewItems.length})
            </button>
          </div>
          <div style={{fontSize:12,color:"#808080",marginBottom:14}}>
            {websiteReviewItems.length} Website FI{websiteReviewItems.length===1?"":"s"} currently in Review — no future Design Review date scheduled means it needs attention
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:12}}>
            <div>
              <div style={{fontSize:12,fontWeight:600,color:"#7f1d1d",marginBottom:8}}>🚨 Needs attention ({designNeedsAttention.length})</div>
              {designNeedsAttention.length===0
                ? <div style={{fontSize:12,color:"#808080",fontStyle:"italic"}}>None — every FI in Review has a future design review scheduled</div>
                : <div style={{display:"flex",flexDirection:"column",gap:6}}>
                    {designNeedsAttention.map(r=>(
                      <div key={r.fiNum} style={{background:"rgba(220,38,38,.05)",borderLeft:"3px solid #dc2626",borderRadius:6,padding:"6px 10px"}}>
                        <div style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{r.account}</div>
                        <div style={{fontSize:11,color:"#991b1b"}}>
                          {r.fiOwner} · {r.designReview ? "Review passed "+r.designReview.toLocaleDateString("en-US",{month:"short",day:"numeric"}) : "No design review scheduled"}
                        </div>
                      </div>
                    ))}
                  </div>}
            </div>
            <div>
              <div style={{fontSize:12,fontWeight:600,color:"#92400e",marginBottom:8}}>⏰ Due today ({designDueToday.length})</div>
              {designDueToday.length===0
                ? <div style={{fontSize:12,color:"#808080",fontStyle:"italic"}}>None scheduled for today</div>
                : <div style={{display:"flex",flexDirection:"column",gap:6}}>
                    {designDueToday.map(r=>(
                      <div key={r.fiNum} style={{background:"rgba(217,119,6,.05)",borderLeft:"3px solid #d97706",borderRadius:6,padding:"6px 10px"}}>
                        <div style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{r.account}</div>
                        <div style={{fontSize:11,color:"#92400e"}}>{r.fiOwner} · Scheduled today</div>
                      </div>
                    ))}
                  </div>}
            </div>
            <div>
              <div style={{fontSize:12,fontWeight:600,color:"#166534",marginBottom:8}}>✓ Good for now ({designScheduled.length})</div>
              {designScheduled.length===0
                ? <div style={{fontSize:12,color:"#808080",fontStyle:"italic"}}>None currently scheduled ahead</div>
                : <div style={{display:"flex",flexDirection:"column",gap:6}}>
                    {designScheduled.map(r=>(
                      <div key={r.fiNum} style={{background:"rgba(22,163,74,.05)",borderLeft:"3px solid #16a34a",borderRadius:6,padding:"6px 10px"}}>
                        <div style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{r.account}</div>
                        <div style={{fontSize:11,color:"#166534"}}>{r.fiOwner} · Scheduled {r.designReview.toLocaleDateString("en-US",{month:"short",day:"numeric"})}</div>
                      </div>
                    ))}
                  </div>}
            </div>
          </div>
        </div>
      )}

      {queryWorthyItems.length>0 && (
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:4}}>🔍 Should we query these accounts?</div>
          <div style={{fontSize:12,color:"#808080",marginBottom:14}}>
            {queryWorthyItems.length} Social or Website FI{queryWorthyItems.length===1?"":"s"} stuck in Consultation or Voice of the Client for over {FI_QUERY_AGING_DAYS} days — automated follow-up alone hasn't moved these. Might be worth a direct check-in.
          </div>
          <div style={{display:"flex",flexDirection:"column",gap:6}}>
            {queryWorthyItems.map(r=>(
              <div key={r.fiNum} style={{display:"flex",justifyContent:"space-between",alignItems:"center",background:"rgba(217,119,6,.05)",borderLeft:"3px solid #d97706",borderRadius:6,padding:"6px 10px"}}>
                <div>
                  <div style={{fontSize:12,fontWeight:600,color:"#29355D"}}>{r.account}</div>
                  <div style={{fontSize:11,color:"#92400e"}}>{r.fiOwner} · {r.fiType} · {r.func}</div>
                </div>
                <div style={{fontSize:12,fontWeight:600,color:"#d97706",whiteSpace:"nowrap"}}>{fmt1(r.aging)}d</div>
              </div>
            ))}
          </div>
        </div>
      )}

      <div style={S.card}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>
            {typeFilter||funcFilter ? [typeFilter,funcFilter].filter(Boolean).join(" — ") : "All Fulfillment Items"} ({sorted.length}) — sorted by FI Owner, then Onboarding Form Owner
          </div>
          <button onClick={()=>{
            if (!sorted.length) return;
            const slaLabel = r => {
              if (FI_ALWAYS_URGENT_FUNCTIONS.has(r.func)) return "Always urgent";
              if (r.fiType==="Website FI" && r.func==="Review") return "24h past Design Review date";
              if (r.func==="Consultation") return "24h past Activation/Kickoff Call";
              const days = FI_SLA_DAYS[r.func];
              return days!=null ? days+" day"+(days===1?"":"s") : "";
            };
            const headers = ["FI Type","Coach","FI Owner","Onboarding Form Owner","Account","Current Function","Function Aging (Days)","Total FI Aging (Days)","SLA Threshold","Design Review","MC Activation Call","Kickoff Call","Urgent","Why Urgent","FI Number","Onboarding Form Number"];
            const csvRows = sorted.map(r => [
              r.fiType, FI_COACH_EMAIL_MAP[r.coach] ? r.coach.replace(/([a-z])([A-Z])/g,"$1 $2").replace(/O'/,"O\u2019") : r.coach,
              r.fiOwner, r.ofOwner, r.account, r.func, fmt1(r.aging), fmt1(r.totalAging), slaLabel(r),
              r.designReview ? r.designReview.toLocaleDateString("en-US") : "",
              r.mcActivationCall ? r.mcActivationCall.toLocaleString("en-US") : "",
              r.kickoffCall ? r.kickoffCall.toLocaleString("en-US") : "",
              fiIsUrgent(r) ? "Yes" : "No", fiUrgentReason(r), r.fiNum, r.ofNum,
            ]);
            const csv = [headers, ...csvRows].map(row => row.map(v=>{
              const s = String(v??"").replace(/"/g,'""');
              return s.includes(",")||s.includes('"') ? '"'+s+'"' : s;
            }).join(",")).join("\n");
            const a = document.createElement("a");
            a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
            a.download = "fulfillment-items-"+(typeFilter||"all")+(urgentOnly?"-urgent":"")+"-"+new Date().toISOString().slice(0,10)+".csv";
            a.click();
          }}
            style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#29355D",fontSize:13,fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}>
            ⬇ Export CSV ({sorted.length})
          </button>
        </div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:1000}}>
            <thead>
              <tr>
                <th style={S.th} onClick={()=>onSort("fiType")}>FI Type{sortArrow("fiType")}</th>
                <th style={S.th} onClick={()=>onSort("coach")}>Coach{sortArrow("coach")}</th>
                <th style={S.th} onClick={()=>onSort("fiOwner")}>FI Owner{sortArrow("fiOwner")}</th>
                <th style={S.th} onClick={()=>onSort("ofOwner")}>Onboarding Form Owner{sortArrow("ofOwner")}</th>
                <th style={S.th} onClick={()=>onSort("account")}>Account{sortArrow("account")}</th>
                <th style={S.th} onClick={()=>onSort("func")}>Current Function{sortArrow("func")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("aging")}>Function Aging (Days){sortArrow("aging")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("totalAging")}>Total FI Aging (Days){sortArrow("totalAging")}</th>
                <th style={S.th} onClick={()=>onSort("fiNum")}>FI Number{sortArrow("fiNum")}</th>
                <th style={S.th} onClick={()=>onSort("ofNum")}>Onboarding Form Number{sortArrow("ofNum")}</th>
              </tr>
            </thead>
            <tbody>
              {sorted.map((r,i) => {
                const urgent = fiIsUrgent(r);
                return (
                <tr key={r.fiNum+"-"+i} style={urgent?{background:"rgba(220,38,38,.05)"}:undefined}>
                  <td style={S.td}>
                    <span style={{fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:20,
                      background:r.fiType==="Social FI"?"rgba(217,119,6,.1)":"rgba(42,120,214,.1)",
                      color:r.fiType==="Social FI"?"#d97706":"#2a78d6"}}>{r.fiType}</span>
                  </td>
                  <td style={S.td}>{FI_COACH_EMAIL_MAP[r.coach] ? r.coach.replace(/([a-z])([A-Z])/g,"$1 $2").replace(/O'/,"O\u2019") : <span style={{color:"#d97706"}}>{r.coach} ⚠</span>}</td>
                  <td style={{...S.td,fontWeight:600}}>{r.fiOwner}</td>
                  <td style={S.td}>{r.ofOwner}</td>
                  <td style={S.td}>{r.account}</td>
                  <td style={S.td}>
                    <div>{r.func}</div>
                    {urgent && <div style={{marginTop:3}}>
                      <span style={{fontSize:10,fontWeight:700,padding:"1px 6px",borderRadius:20,background:"#dc2626",color:"#fff",whiteSpace:"nowrap",display:"inline-block"}}>🚨 URGENT</span>
                      <div style={{fontSize:11,color:"#dc2626",marginTop:2}}>{fiUrgentReason(r)}</div>
                    </div>}
                  </td>
                  <td style={{...S.td,textAlign:"right",fontWeight:600,color:urgent?"#dc2626":r.aging>10?"#d97706":"#29355D"}}>{fmt1(r.aging)}</td>
                  <td style={{...S.td,textAlign:"right",color:"#808080"}}>{fmt1(r.totalAging)}</td>
                  <td style={S.td}>{r.fiNum}</td>
                  <td style={S.td}>{r.ofNum}</td>
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════
// CADENCE — dedicated page mirroring the Calls/Fulfillment Items pattern.
// Source: cadenceFull (Master_Report-equivalent live touchpoint export).
// Account details on the touchpoint list use acctNameToAcct (normalized
// account-name match against Current SaaS Revenue) — same caveat as the
// Calls page's email match: this is "probably right," not "definitely
// right," since company names drift between systems.
// ═══════════════════════════════════════════════════════════════════════════
// ── Cadence (Salesforce) — static snapshot view ─────────────────────────────
// Matches CadenceView's visual language (tile row + sortable per-CSM table)
// as closely as the underlying data allows. What's NOT here, because the
// snapshot doesn't carry this granularity: the period filter (Today/This
// week/etc — this is a single point-in-time pull, not re-queryable by date),
// the per-account touchpoint list, and the completion-rate-by-cadence-name
// breakdown. Skipped/Removed counts are folded into "Assigned" the same way
// CadenceView treats them, but aren't broken out as their own columns here.
// ── Accounts with No Activity ────────────────────────────────────────────
// If an account is on this list, it needs immediate attention — CSMs whose
// clients have gone this long without a call are actively at risk. Sorted
// by days since last call, worst first, by default.
function NoActivityView({rows=[], filterCoach="", filterCSM="", managerCoaches=null}) {
  const [sortCol, setSortCol] = React.useState("daysSinceLastCall");
  const [sortDir, setSortDir] = React.useState("desc");

  const scoped = rows.filter(r => {
    if (managerCoaches && !(r.coach && managerCoaches.includes(r.coach))) return false;
    if (filterCoach && r.coach !== filterCoach) return false;
    if (filterCSM && r.csm !== filterCSM) return false;
    return true;
  });

  const onSort = col => { if (sortCol===col) setSortDir(d=>d==="asc"?"desc":"asc"); else { setSortCol(col); setSortDir("desc"); } };
  const sorted = [...scoped].sort((a,b) => {
    const av=a[sortCol], bv=b[sortCol];
    let cmp = typeof av==="number" ? (av??-1)-(bv??-1) : String(av||"").toLowerCase().localeCompare(String(bv||"").toLowerCase());
    return sortDir==="asc" ? cmp : -cmp;
  });
  const sortArrow = col => sortCol===col ? (sortDir==="asc"?" ↑":" ↓") : "";

  const urgentCount = scoped.filter(r=>r.daysSinceLastCall>=30).length;
  const avgDays = scoped.length>0 ? Math.round(scoped.reduce((s,r)=>s+r.daysSinceLastCall,0)/scoped.length) : 0;
  const dayColor = d => d>=30 ? "#dc2626" : "#5378FC";

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap",cursor:"pointer"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
  };

  if (scoped.length===0) return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{background:"#fffbeb",border:"1px solid #fcd34d",borderLeft:"4px solid #f59e0b",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:13,color:"#78350f",lineHeight:1.4}}>
        <strong>ℹ️ No Activity Accounts are updated on a weekly basis.</strong> Please make sure to do a full refresh to ensure the most recent data is shown.
      </div>
      <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:16}}>🚨 Accounts with No Activity</div>
      <div style={{...S.card,textAlign:"center",padding:"40px 20px",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>🚨</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>No Activity — waiting on data</div>
        <div style={{fontSize:12}}>Confirm the "No Activity" sheet is published and populated.</div>
      </div>
    </div>
  );

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{background:"#fffbeb",border:"1px solid #fcd34d",borderLeft:"4px solid #f59e0b",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:13,color:"#78350f",lineHeight:1.4}}>
        <strong>ℹ️ No Activity Accounts are updated on a weekly basis.</strong> Please make sure to do a full refresh to ensure the most recent data is shown.
      </div>
      <div style={{marginBottom:16}}>
        <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:2}}>🚨 Accounts with No Activity</div>
        <div style={{fontSize:13,color:"#808080"}}>{scoped.length} account{scoped.length===1?"":"s"} in scope — if it's on this list, it needs immediate attention</div>
      </div>

      <div style={{display:"grid",gridTemplateColumns:"repeat(3,minmax(0,1fr))",gap:10,marginBottom:14}}>
        <div style={S.tile}>
          <div style={{fontSize:12,color:"#808080",marginBottom:4}}>Total accounts</div>
          <div style={{fontSize:22,fontWeight:700,color:"#29355D",lineHeight:1,marginBottom:3}}>{scoped.length}</div>
        </div>
        <div style={{...S.tile,background:"rgba(220,38,38,.06)"}}>
          <div style={{fontSize:12,color:"#991b1b",marginBottom:4}}>🚨 30+ days</div>
          <div style={{fontSize:22,fontWeight:700,color:"#dc2626",lineHeight:1,marginBottom:3}}>{urgentCount}</div>
        </div>
        <div style={S.tile}>
          <div style={{fontSize:12,color:"#808080",marginBottom:4}}>Avg. days since last call</div>
          <div style={{fontSize:22,fontWeight:700,color:"#29355D",lineHeight:1,marginBottom:3}}>{avgDays}</div>
        </div>
      </div>

      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>Accounts, worst first</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:800}}>
            <thead>
              <tr>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("csm")}>CSM{sortArrow("csm")}</th>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("account")}>Account{sortArrow("account")}</th>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("eid")}>Enterprise ID{sortArrow("eid")}</th>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("cerNumber")}>CER Number{sortArrow("cerNumber")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("daysSinceLastCall")}>Days Since Last Call{sortArrow("daysSinceLastCall")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("formAgingDays")}>Form Aging{sortArrow("formAgingDays")}</th>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("cadenceStage")}>Stage{sortArrow("cadenceStage")}</th>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("lastOutcome")}>Last Outcome{sortArrow("lastOutcome")}</th>
              </tr>
            </thead>
            <tbody>
              {sorted.map((r,i)=>(
                <tr key={r.eid+"-"+i}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{dispName(r.csm)}</td>
                  <td style={{...S.td,textAlign:"left"}}>{r.account}</td>
                  <td style={{...S.td,textAlign:"left",fontFamily:"monospace",fontSize:12,color:"#808080"}}>{r.eid||"--"}</td>
                  <td style={{...S.td,textAlign:"left",color:"#808080"}}>{r.cerNumber||"--"}</td>
                  <td style={{...S.td,textAlign:"right",fontWeight:700,color:dayColor(r.daysSinceLastCall)}}>{r.daysSinceLastCall}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.formAgingDays!=null?Math.round(r.formAgingDays):"--"}</td>
                  <td style={{...S.td,textAlign:"left"}}>{r.cadenceStage||"--"}</td>
                  <td style={{...S.td,textAlign:"left",color:"#808080"}}>{r.lastOutcome||"--"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function CadenceSFView({filterCoach="", filterCSM="", managerCoaches=null}) {
  const [sortCol, setSortCol] = React.useState("csm");
  const [sortDir, setSortDir] = React.useState("asc");

  const rows = CADENCE_SF_SNAPSHOT.map(r => {
    const csm = norm(r.n) || r.n;
    const i = lk(csm);
    if (managerCoaches && !(i && managerCoaches.includes(i.c))) return null;
    if (filterCoach && (!i || i.c!==filterCoach)) return null;
    if (filterCSM && csm!==filterCSM) return null;
    const resolved = r.completed; // snapshot doesn't separately track skipped here
    return {csm, assigned:r.assigned, due:r.due, completed:r.completed, open:r.open, overdue:r.overdue, rate: resolved>0 ? r.completed/(r.completed+r.open) : null};
  }).filter(Boolean);

  const totalAssigned = rows.reduce((s,r)=>s+r.assigned,0);
  const totalDue      = rows.reduce((s,r)=>s+r.due,0);
  const totalCompleted= rows.reduce((s,r)=>s+r.completed,0);
  const totalOpen     = rows.reduce((s,r)=>s+r.open,0);
  const totalOverdue  = rows.reduce((s,r)=>s+r.overdue,0);
  const completionRate = (totalCompleted+totalOpen)>0 ? totalCompleted/(totalCompleted+totalOpen) : null;

  const onSort = col => { if (sortCol===col) setSortDir(d=>d==="asc"?"desc":"asc"); else { setSortCol(col); setSortDir("asc"); } };
  const sortedRows = [...rows].sort((a,b) => {
    const av=a[sortCol], bv=b[sortCol];
    let cmp = typeof av==="number" ? av-bv : String(av||"").toLowerCase().localeCompare(String(bv||"").toLowerCase());
    return sortDir==="asc" ? cmp : -cmp;
  });
  const sortArrow = col => sortCol===col ? (sortDir==="asc"?" ↑":" ↓") : "";

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap",cursor:"pointer"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
  };

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{marginBottom:16}}>
        <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:2}}>📅 Cadence (Salesforce)</div>
        <div style={{fontSize:13,color:"#808080"}}>{rows.length} CSM{rows.length===1?"":"s"} in scope · one-time static snapshot, not live</div>
      </div>

      <div style={{background:"rgba(83,120,252,.08)",border:"0.5px solid rgba(83,120,252,.3)",borderRadius:8,padding:"10px 16px",marginBottom:14,fontSize:12,color:"#29355D"}}>
        <b>Proof of concept</b> — pulled directly from Salesforce (DS_Packages__Touchpoint__c, joined through Cadence Member to the Assigned user) instead of the manual Google Sheets export the rest of this page uses. This is a one-time snapshot, not a live connection — the deployed app has no way to authenticate to Salesforce on its own yet.
      </div>

      {/* KPI tiles */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(5,minmax(0,1fr))",gap:10,marginBottom:14}}>
        {[
          {l:"Assigned",   v:totalAssigned, sub:"total", col:"#29355D"},
          {l:"Due (Open)", v:totalDue, sub:"due today", col:"#5378FC"},
          {l:"Completed",  v:totalCompleted, sub:"resolved", col:"#16a34a"},
          {l:"🚨 Overdue", v:totalOverdue, sub:"open + past due", col:"#dc2626"},
          {l:"Completion rate", v:completionRate!=null?Math.round(completionRate*100)+"%":"--", sub:"completed vs open", col:"#29355D"},
        ].map(t=>(
          <div key={t.l} style={S.tile}>
            <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:22,fontWeight:700,color:t.col,lineHeight:1,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:11,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      {totalOverdue>0 && (
        <div style={{background:"rgba(220,38,38,.06)",border:"0.5px solid rgba(220,38,38,.35)",borderRadius:12,padding:"14px 20px",marginBottom:14}}>
          <div style={{fontSize:14,fontWeight:700,color:"#7f1d1d"}}>🚨 {totalOverdue} touchpoint{totalOverdue===1?"":"s"} past due, org-wide</div>
          <div style={{fontSize:12,color:"#991b1b",marginTop:2}}>Sort the table below by Overdue to see who needs attention first.</div>
        </div>
      )}

      {/* Per-CSM table */}
      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>CSM cadence performance — Salesforce snapshot</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:700}}>
            <thead>
              <tr>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("csm")}>CSM{sortArrow("csm")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("assigned")}>Assigned{sortArrow("assigned")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("due")}>Due{sortArrow("due")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("completed")}>Completed{sortArrow("completed")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("open")}>Open{sortArrow("open")}</th>
                <th style={{...S.th,textAlign:"right",color:"#dc2626"}} onClick={()=>onSort("overdue")}>Overdue{sortArrow("overdue")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("rate")}>Completion Rate{sortArrow("rate")}</th>
              </tr>
            </thead>
            <tbody>
              {sortedRows.map(r=>(
                <tr key={r.csm}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{dispName(r.csm)}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.assigned}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.due}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.completed}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.open}</td>
                  <td style={{...S.td,textAlign:"right",color:r.overdue>0?"#dc2626":"#aaa",fontWeight:r.overdue>0?600:400}}>{r.overdue}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.rate!=null?Math.round(r.rate*100)+"%":"--"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function TalkTimeView({records=[], filterCoach="", filterCSM="", managerCoaches=null}) {
  const [sortCol, setSortCol] = React.useState("totalSeconds");
  const [sortDir, setSortDir] = React.useState("desc");
  const [ttDateFilter, setTtDateFilter] = React.useState("this_week");
  const [ttCustomFrom, setTtCustomFrom] = React.useState("");
  const [ttCustomTo, setTtCustomTo] = React.useState("");

  const fmtHM = sec => {
    const h = Math.floor(sec/3600), m = Math.floor((sec%3600)/60);
    return h+"h "+m+"m";
  };

  // Same calendar-based filter logic as the Calls tab (Today/This week/This
  // month/etc.) — kept local rather than shared, matching how the Calls
  // filter itself isn't extracted into a shared utility either. Ready for
  // when this sheet accumulates more than one reporting window of history;
  // with only ~2 weeks of data today most of these will show the same
  // results as "All".
  const getMondayOf = d => {
    const dt = new Date(d); dt.setHours(0,0,0,0);
    const day = dt.getDay();
    dt.setDate(dt.getDate() - (day === 0 ? 6 : day - 1));
    return dt;
  };
  // Deliberately NOT using getNowForCsm here, unlike Calls — this is a
  // daily-overwrite report that can genuinely lag a day behind (it hasn't
  // refreshed for a CSM's own "today" yet), so their most recent real data
  // sits on the date the report itself shows, not on a timezone-shifted
  // "yesterday" that may not have been reported yet at all. Using the raw
  // dates as recorded avoids a mismatch between the label and the data.
  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0,0,0,0);
  const todayEnd   = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999);
  const yestStart  = new Date(todayStart); yestStart.setDate(todayStart.getDate()-1);
  const yestEnd    = new Date(todayEnd);   yestEnd.setDate(todayEnd.getDate()-1);
  const tmrwStart  = new Date(todayStart); tmrwStart.setDate(todayStart.getDate()+1);
  const tmrwEnd    = new Date(todayEnd);   tmrwEnd.setDate(todayEnd.getDate()+1);
  const thisWeekMon = getMondayOf(now);
  const thisWeekSun = new Date(thisWeekMon); thisWeekSun.setDate(thisWeekMon.getDate()+6); thisWeekSun.setHours(23,59,59,999);
  const nextWeekMon = new Date(thisWeekMon); nextWeekMon.setDate(thisWeekMon.getDate()+7);
  const nextWeekSun = new Date(nextWeekMon); nextWeekSun.setDate(nextWeekMon.getDate()+6); nextWeekSun.setHours(23,59,59,999);
  const lastWeekMon = new Date(thisWeekMon); lastWeekMon.setDate(thisWeekMon.getDate()-7);
  const lastWeekSun = new Date(thisWeekMon); lastWeekSun.setDate(thisWeekMon.getDate()-1); lastWeekSun.setHours(23,59,59,999);
  const thisMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const thisMonthEnd   = new Date(now.getFullYear(), now.getMonth()+1, 0, 23,59,59,999);
  const lastMonthStart = new Date(now.getFullYear(), now.getMonth()-1, 1);
  const lastMonthEnd   = new Date(now.getFullYear(), now.getMonth(), 0, 23,59,59,999);
  const curQ = Math.floor(now.getMonth()/3);
  const lastQStartMonth = curQ===0 ? 9 : (curQ-1)*3;
  const lastQStartYear  = curQ===0 ? now.getFullYear()-1 : now.getFullYear();
  const lastQStart = new Date(lastQStartYear, lastQStartMonth, 1);
  const lastQEnd   = new Date(lastQStartYear, lastQStartMonth+3, 0, 23,59,59,999);

  const matchesDateFilter = d => {
    if (ttDateFilter==="today")        return d>=todayStart && d<=todayEnd;
    if (ttDateFilter==="yesterday")    return d>=yestStart && d<=yestEnd;
    if (ttDateFilter==="tomorrow")     return d>=tmrwStart && d<=tmrwEnd;
    if (ttDateFilter==="this_week")    return d>=thisWeekMon && d<=thisWeekSun;
    if (ttDateFilter==="next_week")    return d>=nextWeekMon && d<=nextWeekSun;
    if (ttDateFilter==="last_week")    return d>=lastWeekMon && d<=lastWeekSun;
    if (ttDateFilter==="this_month")   return d>=thisMonthStart && d<=thisMonthEnd;
    if (ttDateFilter==="last_month")   return d>=lastMonthStart && d<=lastMonthEnd;
    if (ttDateFilter==="last_quarter") return d>=lastQStart && d<=lastQEnd;
    if (ttDateFilter==="custom" && ttCustomFrom && ttCustomTo) {
      return d>=new Date(ttCustomFrom) && d<=new Date(ttCustomTo+"T23:59:59.999");
    }
    return true; // all
  };
  const filteredRecords = records.filter(rec => matchesDateFilter(rec.date));
  const rows = aggregateTalkTime(filteredRecords);

  // Attach coach + manager to each row via the roster — same lookup pattern
  // used consistently everywhere else in the app (lk() for coach, then
  // check which manager's coach list includes that coach's email).
  const enriched = rows.map(r => {
    const info = lk(r.csm);
    const coachEmail = info ? info.c : null;
    const coach = coachEmail ? (COACHES.find(c=>c.e===coachEmail)||{}).n || "" : "";
    const manager = coachEmail ? (MANAGERS.find(m=>m.coaches.includes(coachEmail))||{}).n || "" : "";
    return {...r, coachEmail, coach, manager};
  }).filter(r => r.coachEmail); // drop anything that doesn't match a real CSM on the roster

  let scoped = enriched;
  if (filterCoach) scoped = scoped.filter(r => r.coachEmail===filterCoach);
  else if (managerCoaches) scoped = scoped.filter(r => managerCoaches.includes(r.coachEmail));
  if (filterCSM) scoped = scoped.filter(r => r.csm===filterCSM);

  const sorted = [...scoped].sort((a,b) => {
    const av = a[sortCol], bv = b[sortCol];
    const cmp = typeof av==="string" ? String(av).toLowerCase().localeCompare(String(bv).toLowerCase()) : (av??0)-(bv??0);
    return sortDir==="asc" ? cmp : -cmp;
  });

  const onSort = col => {
    if (sortCol===col) setSortDir(d=>d==="asc"?"desc":"asc");
    else { setSortCol(col); setSortDir(col==="csm"||col==="coach"||col==="manager" ? "asc" : "desc"); }
  };
  const S_th = {padding:"8px 12px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,cursor:"pointer",whiteSpace:"nowrap",borderBottom:"0.5px solid rgba(41,53,93,.08)"};
  const arrow = col => sortCol===col ? (sortDir==="asc"?"↑":"↓") : "";

  const totalSeconds = scoped.reduce((s,r)=>s+r.totalSeconds,0);
  const totalAccepted = scoped.reduce((s,r)=>s+r.accepted,0);
  // Days in the reporting period — every agent shares the same set of date
  // columns in the pivot source, so the max daysLogged across the team is
  // the true period length, not just one CSM's own working days.
  const numDays = Math.max(...scoped.map(r=>r.daysLogged), 1);
  const dailyAvgTeamTalkTime = totalSeconds / numDays;
  const dailyAvgAccepted = totalAccepted / numDays;
  // Average of each CSM's OWN daily rate (their total ÷ their days actually
  // worked) — a "typical CSM's day," distinct from the team-wide total
  // above divided by the period length.
  const avgAcrossTeam = scoped.length ? scoped.reduce((s,r)=>s+r.avgDailySeconds,0)/scoped.length : 0;

  if (records.length===0) return (
    <div style={{background:"#fff",borderRadius:12,padding:"40px 20px",textAlign:"center",color:"#808080"}}>
      <div style={{fontSize:32,marginBottom:12}}>📞</div>
      <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Talk Time — waiting on data</div>
      <div style={{fontSize:12}}>Confirm the Talk Time sheet is populated and published to populate this view.</div>
    </div>
  );

  const dateFilterBar = (
    <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap",marginBottom:16}}>
      {[["yesterday","Yesterday"],["this_week","This week"],["this_month","This month"],["last_month","Last month"],["custom","Custom"]].map(([v,l])=>(
        <button key={v} onClick={()=>setTtDateFilter(v)}
          style={{padding:"4px 10px",borderRadius:20,border:"0.5px solid "+(ttDateFilter===v?"#29355D":"rgba(41,53,93,.15)"),
            background:ttDateFilter===v?"#29355D":"#fff",color:ttDateFilter===v?"#fff":"#808080",
            fontSize:13,fontWeight:500,cursor:"pointer"}}>
          {l}
        </button>
      ))}
      {ttDateFilter==="custom"&&<>
        <input type="date" value={ttCustomFrom} onChange={e=>setTtCustomFrom(e.target.value)}
          style={{padding:"4px 8px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",fontSize:13}}/>
        <span style={{fontSize:13,color:"#808080"}}>to</span>
        <input type="date" value={ttCustomTo} onChange={e=>setTtCustomTo(e.target.value)}
          style={{padding:"4px 8px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",fontSize:13}}/>
      </>}
    </div>
  );

  if (rows.length===0) return (
    <div>
      {dateFilterBar}
      <div style={{background:"#fff",borderRadius:12,padding:"40px 20px",textAlign:"center",color:"#808080"}}>
        <div style={{fontSize:32,marginBottom:12}}>📅</div>
        <div style={{fontSize:14,fontWeight:500,color:"#29355D",marginBottom:8}}>Nothing in this date range</div>
        <div style={{fontSize:12}}>Try a different filter, or "All" to see everything in the sheet.</div>
      </div>
    </div>
  );

  return (
    <div>
      {dateFilterBar}
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:16,marginBottom:16}}>
        <div style={{background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)"}}>
          <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:6}}>Daily avg talk time (team)</div>
          <div style={{fontSize:24,fontWeight:600,color:"#29355D"}}>{fmtHM(dailyAvgTeamTalkTime)}</div>
          <div style={{fontSize:12,color:"#808080",marginTop:4}}>{scoped.length} CSMs · {numDays} days in period</div>
        </div>
        <div style={{background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)"}}>
          <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:6}}>Avg daily talk time (per CSM)</div>
          <div style={{fontSize:24,fontWeight:600,color:"#29355D"}}>{fmtHM(avgAcrossTeam)}</div>
        </div>
        <div style={{background:"#fff",borderRadius:12,padding:"20px 24px",boxShadow:"0 1px 4px rgba(41,53,93,.07)"}}>
          <div style={{fontSize:12,color:"#808080",fontWeight:500,textTransform:"uppercase",marginBottom:6}}>Daily avg accepted calls</div>
          <div style={{fontSize:24,fontWeight:600,color:"#29355D"}}>{dailyAvgAccepted.toFixed(1)}</div>
        </div>
      </div>

      <div style={{background:"#fff",borderRadius:12,boxShadow:"0 1px 4px rgba(41,53,93,.07)",overflow:"hidden"}}>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
            <thead><tr>
              <th onClick={()=>onSort("csm")} style={{...S_th,textAlign:"left"}}>CSM {arrow("csm")}</th>
              <th onClick={()=>onSort("coach")} style={{...S_th,textAlign:"left"}}>Coach {arrow("coach")}</th>
              <th onClick={()=>onSort("manager")} style={{...S_th,textAlign:"left"}}>Manager {arrow("manager")}</th>
              <th onClick={()=>onSort("totalSeconds")} style={{...S_th,textAlign:"right"}}>Total talk time {arrow("totalSeconds")}</th>
              <th onClick={()=>onSort("daysWithCalls")} style={{...S_th,textAlign:"right"}}>Days worked {arrow("daysWithCalls")}</th>
              <th onClick={()=>onSort("avgDailySeconds")} style={{...S_th,textAlign:"right"}}>Avg / day {arrow("avgDailySeconds")}</th>
              <th onClick={()=>onSort("accepted")} style={{...S_th,textAlign:"right"}}>Accepted {arrow("accepted")}</th>
            </tr></thead>
            <tbody>
              {sorted.map(r=>(
                <tr key={r.csm} style={{borderBottom:"0.5px solid rgba(41,53,93,.04)"}}>
                  <td style={{padding:"7px 12px",fontWeight:500,color:"#29355D"}}>{dispName(r.csm)}</td>
                  <td style={{padding:"7px 12px",color:"#808080"}}>{r.coach}</td>
                  <td style={{padding:"7px 12px",color:"#808080"}}>{r.manager}</td>
                  <td style={{padding:"7px 12px",textAlign:"right",fontWeight:600,color:"#29355D"}}>{fmtHM(r.totalSeconds)}</td>
                  <td style={{padding:"7px 12px",textAlign:"right"}}>{r.daysWithCalls}</td>
                  <td style={{padding:"7px 12px",textAlign:"right"}}>{fmtHM(r.avgDailySeconds)}</td>
                  <td style={{padding:"7px 12px",textAlign:"right"}}>{r.accepted}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function CadenceView({filterCoach="", filterCSM="", managerCoaches=null, cadenceFull=[], acctNameToAcct={}}) {
  const [periodFilter, setPeriodFilter] = React.useState("today"); // today | this_week | next_week | last_week | all
  const [statusFilter, setStatusFilter] = React.useState(""); // "" | "Open" | "Completed" | "Overdue" | "Skipped"
  const [sortCol, setSortCol] = React.useState("csm");
  const [sortDir, setSortDir] = React.useState("asc");
  const [showAllStatuses, setShowAllStatuses] = React.useState(false); // touchpoint list: actionable-only (default) vs everything
  const [pillAccountFilter, setPillAccountFilter] = React.useState(null); // set by clicking a KPI tile or an Unengaged Cadence account pill — narrows the list below to just that click
  const listRef = React.useRef(null);
  const jumpToList = () => { if (listRef.current) listRef.current.scrollIntoView({behavior:"smooth", block:"start"}); };

  const now = new Date();
  const startOfDay = d => { const x=new Date(d); x.setHours(0,0,0,0); return x; };
  const todayStart = startOfDay(now);
  const todayEnd = new Date(todayStart); todayEnd.setHours(23,59,59,999);
  const dow = todayStart.getDay();
  const thisWeekMon = new Date(todayStart); thisWeekMon.setDate(todayStart.getDate()-(dow===0?6:dow-1));
  const thisWeekSun = new Date(thisWeekMon); thisWeekSun.setDate(thisWeekMon.getDate()+6); thisWeekSun.setHours(23,59,59,999);
  const nextWeekMon = new Date(thisWeekMon); nextWeekMon.setDate(thisWeekMon.getDate()+7);
  const nextWeekSun = new Date(nextWeekMon); nextWeekSun.setDate(nextWeekMon.getDate()+6); nextWeekSun.setHours(23,59,59,999);
  const lastWeekMon = new Date(thisWeekMon); lastWeekMon.setDate(thisWeekMon.getDate()-7);
  const lastWeekSun = new Date(thisWeekMon); lastWeekSun.setDate(thisWeekMon.getDate()-1); lastWeekSun.setHours(23,59,59,999);

  const periodBounds = {
    today:      [todayStart, todayEnd],
    this_week:  [thisWeekMon, thisWeekSun],
    next_week:  [nextWeekMon, nextWeekSun],
    last_week:  [lastWeekMon, lastWeekSun],
    all:        null,
  }[periodFilter];

  const periodLabel = {
    today: "Today", this_week: "This week", next_week: "Next week", last_week: "Last week", all: "All",
  }[periodFilter];

  // ── Parse + scope ──────────────────────────────────────────────────────
  // Dedup: this export can accumulate literal duplicate rows (the same real
  // touchpoint pulled into the sheet more than once across appended
  // exports) — same failure mode mapCalls already guards against for
  // bookings. Two rows count as the same touchpoint if CSM, Account,
  // Touchpoint Name, Due Date/Time, and Status all match exactly.
  const seenTouchpoint = new Set();
  const rows = (cadenceFull||[]).map(r => {
    const assigned = String(r["Cadence Member: Assigned"]||"").trim();
    const account  = String(r["Cadence Member: Account"]||"").trim();
    if (!assigned || !account) return null;
    // Most touchpoints are assigned to a roster CSM, but a coach can also
    // be assigned one directly — most commonly for Unengaged Cadence
    // re-engagement outreach a coach handles personally. Those were being
    // silently dropped here since isValidCSM only recognizes roster CSMs,
    // not coaches.
    const coachMatch = COACHES.find(c => norm(c.n)===norm(assigned) || c.n===assigned);
    if (!coachMatch && !isValidCSM(assigned)) return null;
    const csm = coachMatch ? coachMatch.n : (norm(assigned) || assigned);
    const i = coachMatch ? null : lk(csm);
    const coachEmail = coachMatch ? coachMatch.e : (i ? i.c : null);
    if (managerCoaches && !managerCoaches.includes(coachEmail)) return null;
    if (filterCoach && coachEmail!==filterCoach) return null;
    if (filterCSM && csm!==filterCSM) return null;
    const due = new Date(r["Due Date/Time"]);
    const status = String(r["Status"]||"").trim();
    const overdue = String(r["Overdue"]||"").trim()==="1";
    const touchpoint = String(r["Touchpoint: Touchpoint Name"]||"").trim();
    const cadenceName = String(r["Cadence Member: Cadence Name"]||"").trim();
    const dedupKey = [csm, account, touchpoint, r["Due Date/Time"], status, cadenceName].join("|");
    if (seenTouchpoint.has(dedupKey)) return null;
    seenTouchpoint.add(dedupKey);
    return {
      csm, account, due: isNaN(due)?null:due, status, overdue, touchpoint,
      recordType: String(r["Touchpoint: Record Type"]||"").trim(),
      cadenceName,
      acctInfo: acctNameToAcct[normAcctName(account)] || null,
    };
  }).filter(Boolean);

  const inPeriod = r => !periodBounds || (r.due && r.due>=periodBounds[0] && r.due<=periodBounds[1]);
  const scoped = rows.filter(inPeriod);
  // Overdue is ALWAYS computed from the full dataset, not the period-scoped
  // one — a touchpoint that's past due needs to stay visible no matter which
  // period pill happens to be selected. Everything else below still respects
  // the period filter as normal.
  const overdueRows = rows.filter(r => r.status==="Open" && r.overdue);

  // ── KPI tiles ────────────────────────────────────────────────────────────
  const total = scoped.length;
  const dueCount = scoped.filter(r=>r.status==="Open").length;
  const completedCount = scoped.filter(r=>r.status==="Completed").length;
  const overdueCount = overdueRows.length;
  const skippedCount = scoped.filter(r=>r.status==="Skipped").length;
  const resolvedCount = completedCount + skippedCount;
  const completionRate = resolvedCount>0 ? completedCount/resolvedCount : null;

  // ── Breakdown by Cadence Name ────────────────────────────────────────────
  const byCadenceName = {};
  scoped.forEach(r => {
    const key = r.cadenceName || "Unspecified";
    if (!byCadenceName[key]) byCadenceName[key] = {completed:0, skipped:0, open:0};
    if (r.status==="Completed") byCadenceName[key].completed++;
    else if (r.status==="Skipped") byCadenceName[key].skipped++;
    else if (r.status==="Open") byCadenceName[key].open++;
  });

  // "CSM Unengaged Cadence" — a distinct re-engagement cadence, separate
  // from the standard onboarding/nurture cadences, that specifically
  // fires when an account shows signs of going unengaged. Called out on
  // its own here (and mirrored on My Dashboard under the No Activity
  // section) since it's a different signal than "just another cadence" —
  // period-independent like the Overdue count above, since an unengaged
  // account matters regardless of which date filter happens to be active.
  const UNENGAGED_CADENCE_NAME = "CSM Unengaged Cadence";
  const unengagedOpenRows = rows.filter(r => r.cadenceName===UNENGAGED_CADENCE_NAME && r.status==="Open");
  const unengagedOverdueRows = unengagedOpenRows.filter(r => r.overdue);

  // ── Per-CSM table ────────────────────────────────────────────────────────
  // Overdue count per CSM is period-independent (same reasoning as the KPI
  // tile above) — everything else here still reflects the selected period.
  const overdueByCsm = {};
  overdueRows.forEach(r => { overdueByCsm[r.csm] = (overdueByCsm[r.csm]||0) + 1; });

  const byCsm = {};
  scoped.forEach(r => {
    if (!byCsm[r.csm]) byCsm[r.csm] = {due:0, completed:0, open:0, skipped:0};
    const g = byCsm[r.csm];
    if (r.status==="Open") { g.open++; g.due++; }
    if (r.status==="Completed") g.completed++;
    if (r.status==="Skipped") g.skipped++;
  });
  // Make sure a CSM with overdue items still gets a row even if they have no
  // other activity in the currently-selected period.
  Object.keys(overdueByCsm).forEach(csm => { if (!byCsm[csm]) byCsm[csm] = {due:0, completed:0, open:0, skipped:0}; });
  const csmRows = Object.entries(byCsm).map(([csm,g]) => {
    const resolved = g.completed+g.skipped;
    return {csm, ...g, overdue: overdueByCsm[csm]||0, rate: resolved>0 ? g.completed/resolved : null};
  });
  const sortedCsmRows = [...csmRows].sort((a,b) => {
    const av = a[sortCol], bv = b[sortCol];
    let cmp = typeof av==="number" ? av-bv : String(av||"").toLowerCase().localeCompare(String(bv||"").toLowerCase());
    return sortDir==="asc" ? cmp : -cmp;
  });
  const onSort = col => { if (sortCol===col) setSortDir(d=>d==="asc"?"desc":"asc"); else { setSortCol(col); setSortDir("asc"); } };

  // ── Touchpoint list — actionable-only by default (Open, overdue-first) ──
  // Overdue items are always included regardless of the selected period —
  // they need to stay visible even when looking at "Next week," since a
  // touchpoint that's already late doesn't stop being late.
  const listSet = new Set();
  (showAllStatuses ? scoped : scoped.filter(r=>r.status==="Open")).forEach(r=>listSet.add(r));
  overdueRows.forEach(r=>listSet.add(r));
  const listRows = [...listSet]
    .filter(r => !statusFilter || (statusFilter==="Overdue" ? (r.status==="Open"&&r.overdue) : statusFilter==="Unengaged" ? r.cadenceName===UNENGAGED_CADENCE_NAME : r.status===statusFilter))
    .filter(r => !pillAccountFilter || r.account===pillAccountFilter)
    .sort((a,b) => {
      if (a.overdue !== b.overdue) return a.overdue ? -1 : 1;
      return (a.due?.getTime()||0) - (b.due?.getTime()||0);
    });
  const matchedCount = listRows.filter(r=>r.acctInfo).length;

  const S = {
    card:{background:"#fff",borderRadius:12,padding:"18px 22px",boxShadow:"0 1px 4px rgba(41,53,93,.07)",marginBottom:14},
    tile:{background:"rgba(41,53,93,.04)",borderRadius:8,padding:"12px 14px"},
    th:{padding:"8px 10px",fontSize:11,textTransform:"uppercase",color:"#808080",fontWeight:500,letterSpacing:"0.04em",borderBottom:"0.5px solid rgba(41,53,93,.08)",whiteSpace:"nowrap",cursor:"pointer"},
    td:{padding:"8px 10px",borderBottom:"0.5px solid rgba(41,53,93,.05)",color:"#29355D",verticalAlign:"middle"},
  };
  const sortArrow = col => sortCol===col ? (sortDir==="asc"?" ↑":" ↓") : "";

  return (
    <div style={{maxWidth:1200,margin:"0 auto"}}>
      <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:20,fontWeight:700,color:"#29355D",marginBottom:2}}>📅 Cadence</div>
          <div style={{fontSize:13,color:"#808080"}}>{periodLabel} · {total} touchpoint{total===1?"":"s"} in scope</div>
        </div>
        <div style={{display:"flex",gap:6}}>
          {[["today","Today"],["this_week","This week"],["next_week","Next week"],["last_week","Last week"],["all","All"]].map(([v,l])=>(
            <button key={v} onClick={()=>setPeriodFilter(v)}
              style={{padding:"4px 14px",borderRadius:20,fontSize:13,fontWeight:500,cursor:"pointer",
                border:"0.5px solid "+(periodFilter===v?"#29355D":"rgba(41,53,93,.2)"),
                background:periodFilter===v?"#29355D":"#fff",color:periodFilter===v?"#fff":"#808080"}}>
              {l}
            </button>
          ))}
        </div>
      </div>

      {/* KPI tiles */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(6,minmax(0,1fr))",gap:10,marginBottom:14}}>
        {[
          {l:"Total",     v:total, sub:periodLabel, col:"#29355D", onClick:()=>{setShowAllStatuses(true); setStatusFilter(""); setPillAccountFilter(null); jumpToList();}},
          {l:"Due (Open)",v:dueCount, sub:"currently open", col:"#5378FC", onClick:()=>{setShowAllStatuses(false); setStatusFilter("Open"); setPillAccountFilter(null); jumpToList();}},
          {l:"Completed", v:completedCount, sub:"resolved", col:"#16a34a", onClick:()=>{setShowAllStatuses(true); setStatusFilter("Completed"); setPillAccountFilter(null); jumpToList();}},
          {l:"🚨 Overdue",v:overdueCount, sub:"always shown, any period", col:"#dc2626", onClick:()=>{setShowAllStatuses(true); setStatusFilter("Overdue"); setPillAccountFilter(null); jumpToList();}},
          {l:"Skipped",   v:skippedCount, sub:"", col:"#d97706", onClick:()=>{setShowAllStatuses(true); setStatusFilter("Skipped"); setPillAccountFilter(null); jumpToList();}},
          {l:"Completion rate", v:completionRate!=null?Math.round(completionRate*100)+"%":"--", sub:"of resolved", col:"#29355D", onClick:()=>{setShowAllStatuses(true); setStatusFilter(""); setPillAccountFilter(null); jumpToList();}},
        ].map(t=>(
          <div key={t.l} style={{...S.tile, cursor:"pointer"}} onClick={t.onClick}>
            <div style={{fontSize:12,color:"#808080",marginBottom:4}}>{t.l}</div>
            <div style={{fontSize:22,fontWeight:700,color:t.col,lineHeight:1,marginBottom:3}}>{t.v}</div>
            <div style={{fontSize:11,color:"#aaa"}}>{t.sub}</div>
          </div>
        ))}
      </div>

      {/* Overdue callout */}
      {overdueCount>0 && (
        <div style={{background:"rgba(220,38,38,.06)",border:"0.5px solid rgba(220,38,38,.35)",borderRadius:12,padding:"14px 20px",marginBottom:14}}>
          <div style={{fontSize:14,fontWeight:700,color:"#7f1d1d"}}>🚨 {overdueCount} touchpoint{overdueCount===1?"":"s"} past due</div>
          <div style={{fontSize:12,color:"#991b1b",marginTop:2}}>Filter the list below to "Overdue" to see exactly which accounts need attention first.</div>
        </div>
      )}

      {/* Unengaged Cadence callout */}
      {unengagedOpenRows.length>0 && (
        <div style={{background:"rgba(217,119,6,.06)",border:"0.5px solid rgba(217,119,6,.35)",borderRadius:12,padding:"14px 20px",marginBottom:14}}>
          <div onClick={()=>{setShowAllStatuses(true); setStatusFilter("Unengaged"); setPillAccountFilter(null); jumpToList();}} style={{cursor:"pointer"}}>
            <div style={{fontSize:14,fontWeight:700,color:"#7f1d1d"}}>📵 {unengagedOpenRows.length} account{unengagedOpenRows.length===1?"":"s"} in the Unengaged Cadence{unengagedOverdueRows.length>0?" — "+unengagedOverdueRows.length+" overdue":""}</div>
            <div style={{fontSize:12,color:"#92400e",marginTop:2,marginBottom:8}}>These accounts have shown signs of going unengaged and are in the re-engagement cadence, separate from standard onboarding/nurture touchpoints. Click to see the full list below.</div>
          </div>
          <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
            {unengagedOpenRows.slice(0,10).map((r,i)=>(
              <span key={i} onClick={()=>{setShowAllStatuses(true); setStatusFilter(""); setPillAccountFilter(r.account); jumpToList();}}
                style={{fontSize:11,fontWeight:500,padding:"3px 10px",borderRadius:20,cursor:"pointer",background:r.overdue?"rgba(220,38,38,.1)":"rgba(217,119,6,.1)",color:r.overdue?"#7f1d1d":"#92400e"}}>{r.account}{r.overdue?" (overdue)":""}</span>
            ))}
            {unengagedOpenRows.length>10 && <span onClick={()=>{setShowAllStatuses(true); setStatusFilter("Unengaged"); setPillAccountFilter(null); jumpToList();}} style={{fontSize:11,color:"#92400e",padding:"3px 4px",cursor:"pointer",fontWeight:600}}>+{unengagedOpenRows.length-10} more</span>}
          </div>
        </div>
      )}

      {/* Breakdown by Cadence Name */}
      {Object.keys(byCadenceName).length>0 && (
        <div style={S.card}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>Completion rate by cadence — {periodLabel}</div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12}}>
            {Object.entries(byCadenceName).sort((a,b)=>(b[1].completed+b[1].open+b[1].skipped)-(a[1].completed+a[1].open+a[1].skipped)).map(([name,d])=>{
              const resolved = d.completed+d.skipped;
              const rate = resolved>0 ? d.completed/resolved : 0;
              const col = rate>=0.85?"#16a34a":rate>=0.70?"#d97706":"#dc2626";
              return (
                <div key={name} style={{padding:"10px 12px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.1)"}}>
                  <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}>
                    <span style={{fontSize:12,fontWeight:500,color:"#29355D"}}>{name}</span>
                    <span style={{fontSize:12,fontWeight:600,color:col}}>{resolved>0?Math.round(rate*100)+"%":"--"}</span>
                  </div>
                  <div style={{height:5,background:"rgba(0,0,0,.08)",borderRadius:3,marginBottom:5,overflow:"hidden"}}>
                    <div style={{width:(rate*100).toFixed(1)+"%",height:"100%",background:col,borderRadius:3}}/>
                  </div>
                  <div style={{fontSize:12,color:"#808080"}}>{d.completed} completed · {d.open} open · {d.skipped} skipped</div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Per-CSM table */}
      <div style={S.card}>
        <div style={{fontSize:13,fontWeight:600,color:"#29355D",marginBottom:14}}>CSM cadence performance — {periodLabel}</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:700}}>
            <thead>
              <tr>
                <th style={{...S.th,textAlign:"left"}} onClick={()=>onSort("csm")}>CSM{sortArrow("csm")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("due")}>Due{sortArrow("due")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("completed")}>Completed{sortArrow("completed")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("open")}>Open{sortArrow("open")}</th>
                <th style={{...S.th,textAlign:"right",color:"#dc2626"}} onClick={()=>onSort("overdue")}>Overdue{sortArrow("overdue")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("skipped")}>Skipped{sortArrow("skipped")}</th>
                <th style={{...S.th,textAlign:"right"}} onClick={()=>onSort("rate")}>Completion Rate{sortArrow("rate")}</th>
              </tr>
            </thead>
            <tbody>
              {sortedCsmRows.map(r=>(
                <tr key={r.csm}>
                  <td style={{...S.td,textAlign:"left",fontWeight:600}}>{dispName(r.csm)}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.due}</td>
                  <td style={{...S.td,textAlign:"right",color:"#16a34a"}}>{r.completed}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.open}</td>
                  <td style={{...S.td,textAlign:"right",color:r.overdue>0?"#dc2626":"#aaa",fontWeight:r.overdue>0?600:400}}>{r.overdue}</td>
                  <td style={{...S.td,textAlign:"right",color:"#d97706"}}>{r.skipped}</td>
                  <td style={{...S.td,textAlign:"right",fontWeight:600}}>{r.rate!=null?Math.round(r.rate*100)+"%":"--"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Touchpoint list with account details */}
      <div style={S.card} ref={listRef}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:10,marginBottom:4}}>
          <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>
            {showAllStatuses?"All touchpoints":"Actionable touchpoints (Open)"} with account details — {periodLabel}
            {pillAccountFilter && <span style={{marginLeft:8,fontSize:12,fontWeight:500,color:"#5378FC"}}>· filtered to {pillAccountFilter}</span>}
          </div>
          <div style={{display:"flex",gap:6,alignItems:"center"}}>
            {pillAccountFilter && (
              <button onClick={()=>setPillAccountFilter(null)}
                style={{padding:"4px 12px",borderRadius:20,fontSize:12,fontWeight:600,cursor:"pointer",border:"0.5px solid #5378FC",background:"#5378FC",color:"#fff"}}>
                {pillAccountFilter} × 
              </button>
            )}
            <select value={statusFilter} onChange={e=>{ setStatusFilter(e.target.value); if(e.target.value==="Unengaged") setShowAllStatuses(true); }}
              style={{padding:"4px 10px",borderRadius:20,fontSize:12,fontWeight:500,cursor:"pointer",border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#29355D"}}>
              <option value="">All statuses</option>
              <option value="Open">Open</option>
              <option value="Overdue">Overdue only</option>
              <option value="Completed">Completed</option>
              <option value="Skipped">Skipped</option>
              <option value="Unengaged">📵 Unengaged Cadence</option>
            </select>
            <button onClick={()=>setShowAllStatuses(s=>!s)}
              style={{padding:"4px 12px",borderRadius:20,fontSize:12,fontWeight:600,cursor:"pointer",
                border:"0.5px solid "+(showAllStatuses?"#29355D":"rgba(41,53,93,.2)"),
                background:showAllStatuses?"#29355D":"#fff",color:showAllStatuses?"#fff":"#808080"}}>
              {showAllStatuses?"Showing all":"Actionable only"}
            </button>
            <button onClick={()=>{
              if (!listRows.length) return;
              const headers = ["Due Date","Overdue","CSM","Account","EID","Current Revenue","Touchpoint","Cadence","Status"];
              const csvRows = listRows.map(r => [
                r.due ? r.due.toLocaleDateString("en-US") : "",
                r.overdue ? "Yes" : "No",
                dispName(r.csm), r.acctInfo?r.acctInfo.account:r.account,
                r.acctInfo?r.acctInfo.eid:"",
                r.acctInfo?(r.acctInfo.currency||"$")+r.acctInfo.revenue.toLocaleString("en-US",{maximumFractionDigits:0}):"",
                r.touchpoint, r.cadenceName, r.status,
              ]);
              const csv = [headers, ...csvRows].map(row => row.map(v=>{
                const s = String(v??"").replace(/"/g,'""');
                return s.includes(",")||s.includes('"') ? '"'+s+'"' : s;
              }).join(",")).join("\n");
              const a = document.createElement("a");
              a.href = URL.createObjectURL(new Blob([csv],{type:"text/csv"}));
              a.download = "cadence-touchpoints-"+(statusFilter||"all")+"-"+periodFilter+"-"+new Date().toISOString().slice(0,10)+".csv";
              a.click();
            }}
              style={{padding:"4px 12px",borderRadius:20,border:"0.5px solid rgba(41,53,93,.2)",background:"#fff",color:"#29355D",fontSize:12,fontWeight:500,cursor:"pointer",whiteSpace:"nowrap"}}>
              ⬇ Export CSV ({listRows.length})
            </button>
          </div>
        </div>
        <div style={{fontSize:11,color:"#aaa",marginBottom:12}}>
          Matched by account name against Current SaaS Revenue — company names can differ slightly between systems, so not every touchpoint will find a match. {listRows.length>0 && <>{matchedCount} of {listRows.length} matched.</>}
        </div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:900}}>
            <thead>
              <tr>
                {["Due","CSM","Account","EID","Current Revenue","Touchpoint","Cadence","Status"].map(h=>(
                  <th key={h} style={{...S.th,textAlign:h==="Current Revenue"?"right":"left"}}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {listRows.slice(0,200).map((r,i)=>(
                <tr key={i} style={r.overdue?{background:"rgba(220,38,38,.05)"}:undefined}>
                  <td style={S.td}>
                    {r.due?r.due.toLocaleDateString("en-US",{month:"short",day:"numeric"}):"—"}
                    {r.overdue && <span style={{marginLeft:6,fontSize:10,fontWeight:700,padding:"1px 6px",borderRadius:20,background:"#dc2626",color:"#fff"}}>OVERDUE</span>}
                  </td>
                  <td style={{...S.td,fontWeight:600}}>{dispName(r.csm)}</td>
                  <td style={{...S.td,color:r.acctInfo?"#29355D":"#aaa"}}>{r.acctInfo?r.acctInfo.account:r.account}</td>
                  <td style={{...S.td,fontFamily:"monospace",fontSize:11,color:"#808080"}}>{r.acctInfo?r.acctInfo.eid:"—"}</td>
                  <td style={{...S.td,textAlign:"right"}}>{r.acctInfo?(r.acctInfo.currency||"$")+r.acctInfo.revenue.toLocaleString("en-US",{maximumFractionDigits:0}):"—"}</td>
                  <td style={S.td}>{r.touchpoint}</td>
                  <td style={{...S.td,fontSize:11,color:"#808080"}}>{r.cadenceName}</td>
                  <td style={S.td}>{r.status}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {listRows.length>200 && <div style={{fontSize:11,color:"#aaa",marginTop:8,textAlign:"center"}}>Showing first 200 of {listRows.length}.</div>}
          {listRows.length===0 && <div style={{fontSize:12,color:"#aaa",textAlign:"center",padding:"16px 0"}}>Nothing to show for this filter combination.</div>}
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════

export default 
function App() {
  const [unlocked, setUnlocked] = useState(false);
  const [userSession, setUserSession] = useState({role:"master",name:""});
  const isCsmView   = userSession.role==="csm";
  const isCoachView = userSession.role==="coach";
  // Strategic Content Creation (SCC) churn page — restricted to master + Chase
  // Boyd only for now. Widen this (e.g. to individual CSMs) once permissions
  // are extended; don't gate it off filterCoach, since master's team filter
  // selection shouldn't affect master's own access to this page.
  const canSeeSCC = userSession.role==="master" || (isCoachView && userSession.name==="Chase Boyd");
  const [fontScale, setFontScale] = useState(()=>{try{return parseFloat(sessionStorage.getItem(FONT_KEY)||"1");}catch(e){return 1;}});
  const changeFontScale = (delta) => setFontScale(s=>{
    const next = Math.min(1.4, Math.max(0.8, Math.round((s+delta)*10)/10));
    try{sessionStorage.setItem(FONT_KEY, String(next));}catch(e){}
    return next;
  });
  const [csms, setCSMs] = useState([]);
  const [tab, setTab] = useState("coaching");
  const [navMenu, setNavMenu] = useState(false); // Leaderboard ▾ dropdown (Leaderboard / Contests)
  const [trendsTab, setTrendsTab] = useState("performance");
  const [bobTab, setBobTab] = useState("overview");
  const [callsSubTab, setCallsSubTab] = useState("calls");
  const [filterManager, setFilterManager] = useState("");
  const [filterCoach, setFilterCoach] = useState("");
  const [filterCSM, setFilterCSM] = useState("");
  const [status, setStatus] = useState("loading");
  const [updatedAt, setUpdatedAt] = useState(null);
  const [history, setHistory] = useState([]);
  const [onTimeByAccount, setOnTimeByAccount] = useState({});
  const [q3BobCur, setQ3BobCur]   = useState([]); // account-level current rows
  const [domoBoq, setDomoBoq]     = useState([]); // fresh Domo BOQ export rows
  const [q3Supp,  setQ3Supp]      = useState([]); // supplemental SF revenue rows
  const [q2DomoBoq, setQ2DomoBoq] = useState([]); // finalized Q2 account-level BOQ+current rows
  const [skippedCSMs, setSkippedCSMs] = useState([]);
  const [rawRev, setRawRev] = useState([]);
  const [bobData, setBobData] = useState(null);
  const [bobRaw,  setBobRaw]  = useState({bob:{},coachTotals:{},grand:null});
  const [liveBobDet, setLiveBobDet] = useState({});
  const [bobAdj, setBobAdj]         = useState({});
  const [callData, setCallData]     = useState({});
  const [callRaw, setCallRaw]       = useState([]); // raw calls export rows — needed for per-account (email) identity in Capacity view
  const [qamc, setQamc]             = useState({});
  const [qass, setQass]             = useState({});
  const [mcChurn, setMcChurn] = useState({});
  const [bcChurn, setBcChurn] = useState({});
  const [churnAlerts, setChurnAlerts] = useState([]);
  const [cadenceFull, setCadenceFull] = useState([]);
  const [cerAssigned,  setCerAssigned]  = useState([]);
  const [cerCompleted, setCerCompleted] = useState([]);
  const [sccChurn, setSccChurn] = useState([]); // Strategic Content Creation churn log — live once CSV_SCC_CHURN is wired to the published sheet
  const [fiRows, setFiRows] = useState([]); // Fulfillment Items — live from CSV_FI ("FIs Needing Action" sheet)
  const [sfBobLive, setSfBobLive] = useState([]); // Q3 SF-based BoB — live join of CSV_Q3_SF_BOQ + CSV_Q3_SF_CURRENT
  const [sfCurRaw, setSfCurRaw] = useState([]); // raw Current SaaS Revenue rows — kept for the Calls (by email) and Cadence (by account name) account-detail lookups
  const [billingDetailRaw, setBillingDetailRaw] = useState([]); // raw Q3 BoB Billing Detail rows — change events only (see buildBillingBobRowsFromEvents)
  const [billingRosterRaw, setBillingRosterRaw] = useState([]); // raw Q3 BoB Roster rows — every account regardless of activity, for true book size
  const [billingSummaryRaw, setBillingSummaryRaw] = useState([]); // raw Q3 BoB Summary rows — source's own pre-computed per-CSM monthly retention, see renderMonthlyBreakout
  const [billingMovementRaw, setBillingMovementRaw] = useState([]); // raw per-CSM monthly Increase/Decrease/Cancel breakdown, source's own pre-computed figures, see renderMonthlyBreakout
  const [talkTimeRaw, setTalkTimeRaw] = useState([]); // raw daily-overwrite Talk Time export, see mapTalkTime
  const [keapIdcDiag, setKeapIdcDiag] = useState(null); // what the Keap I/D/C tab provides, see describeKeapIdc
  const [newRevDiag, setNewRevDiag] = useState(null); // health of the New Revenue feed, see summarizeNewRevenue
  const [q3FinalRaw, setQ3FinalRaw] = useState([]); // raw Q3 Final BoB product-line rows, see buildQ3FinalRows
  const [noActivityRaw, setNoActivityRaw] = useState([]); // raw "Accounts with No Activity" rows — see mapNoActivity
  const emailToAcct = React.useMemo(() => buildEmailToAccountMap(sfCurRaw), [sfCurRaw]);
  const acctNameToAcct = React.useMemo(() => buildAcctNameToAccountMap(sfCurRaw), [sfCurRaw]);
  // Falls back to the static pre-build snapshot until the live join returns data —
  // same isLive pattern used everywhere else (SCC, FI), so every consumer below
  // (Leaderboard, Coaching, Digest, My Dashboard, AI Coach) degrades gracefully.
  const sfBobSource = sfBobLive || [];
  const sfBobByCsm = React.useMemo(() => summarizeSFBobByCsm(sfBobSource), [sfBobSource]);
  const getSfBob = name => sfBobByCsm[norm(name)||name] || sfBobByCsm[name] || null;
  const billingBobRows = React.useMemo(
    () => buildBillingBobRows(billingDetailRaw),
    [billingDetailRaw]
  );
  const q3FinalRows = React.useMemo(() => buildQ3FinalRows(q3FinalRaw), [q3FinalRaw]);
  const talkTimeMapped = React.useMemo(
    () => mapTalkTime(talkTimeRaw),
    [talkTimeRaw]
  );
  const billingBobByCsm = React.useMemo(
    () => {
      const m = summarizeBillingBobByCsm(billingBobRows);
      const dr = parseDomoSummaryRows(billingSummaryRaw);
      Object.keys(m).forEach(k => { const d = domoRetention(dr.filter(r=>r.csm===k)); if (d) m[k].qtdRet = d.ret; });
      return m;
    },
    [billingBobRows, billingSummaryRaw]
  );
  const noActivityRows = React.useMemo(
    () => mapNoActivity(noActivityRaw),
    [noActivityRaw]
  );
  // Account coverage — book side now sourced from the new billing-based Q3
  // BoB, so "accounts assigned" always equals active+reactive exactly,
  // since both are computed from the identical account set.
  const acctCoverageByCsm = React.useMemo(
    () => buildAccountCoverageByCsm(billingBobRows, cadenceFull, cerAssigned),
    [billingBobRows, cadenceFull, cerAssigned]
  );

  // AI Coach panel state
  const [aiOpen,     setAiOpen]     = useState(false);
  const [aiLoading,  setAiLoading]  = useState(false);
  const [aiResponse, setAiResponse] = useState("");
  const [aiQuestion, setAiQuestion] = useState("");
  const [aiCustom,   setAiCustom]   = useState("");

  const allCSMNames = [...new Set(csms.map(c=>c.name))].sort();

  // Derive coach list for active manager filter
  const managerCoaches = filterManager
    ? (MANAGERS.find(m=>m.id===filterManager)?.coaches||[])
    : null;

  const filteredCSMs = csms.filter(c => {
    const i = lk(c.name);
    if (managerCoaches && !managerCoaches.includes(i&&i.c||c.coach)) return false;
    if (filterCoach && (i&&i.c||c.coach) !== filterCoach) return false;
    if (filterCSM && c.name !== filterCSM) return false;
    return true;
  });

  const activeCoaches = filterCoach ? COACHES.filter(c=>c.e===filterCoach)
    : filterCSM ? COACHES.filter(c=>{const i=lk(filterCSM);return i&&i.c===c.e;})
    : COACHES;

  // Full load on mount (all 6 tabs)
  useEffect(()=>{
    if (!unlocked) return;
    setStatus("loading");

    // Store non-revenue data so revenue polls can reuse it
    let latestRevRows=[], latestNewRevRows=[], latestEmail=[], latestCad=[], latestDue=[], latestOntime=[], latestHistory=[], latestSkipped=[], latestCadenceFull=[], latestBob=[], latestBobDet=[], latestBobAdj=[], latestCalls=[], latestQaMc=[], latestQaSs=[], latestMcChurn=[], latestBcChurn=[], latestChurnAlerts=[];

    function loadAll() {
      // Fire these as small sequential batches, not all 23+ at once. Nearly
      // all of these point at the SAME published Google Sheet (different
      // gid per tab) — a burst of 20+ simultaneous requests to one doc looks
      // like scraping to Google, which starts serving a ServiceLogin
      // redirect instead of CSV for part of the batch. That redirect has no
      // CORS headers, so those fetches fail outright, and — since several
      // calls here used to have no .catch() — a single blocked request could
      // take the ENTIRE Promise.all down, leaving the app stuck on "Loading
      // data from Google Sheet..." forever with no error shown. Every fetch
      // below now catches its own failure (resolves to [] instead of
      // rejecting the whole batch), and batchedAll() caps how many requests
      // are in flight at once so we're less likely to trip the rate limit
      // in the first place.
      const batchedAll = async (promiseFns, batchSize=3, delayMs=600) => {
        const results = [];
        for (let i=0; i<promiseFns.length; i+=batchSize) {
          const batch = promiseFns.slice(i, i+batchSize).map(fn=>fn());
          results.push(...await Promise.all(batch));
          if (i+batchSize < promiseFns.length) await new Promise(r=>setTimeout(r, delayMs));
        }
        return results;
      };

      // Ordered by criticality, not by history — cadence, calls, and BoB feed
      // nearly every tab in the app, so they go first while the rate limit is
      // least likely to have kicked in yet. Lower-traffic/newer sources
      // (CERs, SCC, FI) go last — if anything gets rate-limited, better it's
      // one of these than cadence going blank across every coach's team.
      return batchedAll([
        ()=>fetchCSV(CSV_CADENCE_FULL).catch(()=>[]),
        ()=>fetchCSV(CSV_CALLS).catch(()=>[]),
        ()=>fetchCSV(CSV_DOMO_BOQ).catch(()=>[]),
        ()=>fetchCSV(CSV_REV).catch(()=>[]),
        ()=>fetchCSV(CSV_NEW_REV).catch(()=>[]),
        ()=>fetchCSV(CSV_CAD).catch(()=>[]),
        ()=>fetchCSV(CSV_DUE).catch(()=>[]),
        ()=>fetchCSV(CSV_ONTIME).catch(()=>[]),
        ()=>fetchCSV(CSV_EMAIL).catch(()=>[]),
        ()=>fetchCSV(CSV_HISTORY).catch(()=>[]),
        ()=>fetchCSV(CSV_BOB).catch(()=>[]),
        ()=>fetchCSV(CSV_Q2_DOMO_BOQ).catch(()=>[]),
        ()=>fetchCSV(CSV_SKIPPED).catch(()=>[]),
        ()=>fetchCSV(CSV_BOB_DET).catch(()=>[]),
        ()=>fetchCSV(CSV_BOB_ADJ).catch(()=>[]),
        ()=>fetchCSV(CSV_QA_MC).catch(()=>[]),
        ()=>fetchCSV(CSV_QA_SS).catch(()=>[]),
        ()=>fetchCSV(CSV_MC_CHURN).catch(()=>[]),
        ()=>fetchCSV(CSV_BC_CHURN).catch(()=>[]),
        ()=>fetchCSV(CSV_CHURN_ALERTS).catch(()=>[]),
        ()=>Promise.resolve([]),          // CSV_Q3_CUR — retired, single source now
        ()=>Promise.resolve([]),          // CSV_Q3_SUPP — retired, single source now
        ()=>fetchCSV(CSV_Q3_SF_CURRENT).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_SF_BOQ).catch(()=>[]),
        ()=>fetchCSV(CSV_CER_ASSIGNED).catch(()=>[]),
        ()=>fetchCSV(CSV_CER_COMPLETED).catch(()=>[]),
        ()=>fetchCSV(CSV_FI).catch(()=>[]),
        ()=>fetchCSV(CSV_SCC_CHURN).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_BILLING_DETAIL).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_BILLING_ROSTER).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_BILLING_SUMMARY).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_BILLING_MOVEMENT).catch(()=>[]),
        ()=>fetchCSV(CSV_TALK_TIME).catch(()=>[]),
        ()=>fetchCSV(CSV_NO_ACTIVITY).catch(()=>[]),
        ()=>fetchCSV(CSV_Q3_FINAL).catch(()=>[]),
        ()=>fetchCSV(CSV_KEAP_DETAIL).catch(()=>[]),
        ()=>fetchCSV(CSV_KEAP_IDC).catch(()=>[]),
        ()=>fetchCSV(CSV_KEAP_SUMMARY).catch(()=>[]),
      ]).then(([cadenceFullRows, callRows, domoBoqRows, revRows, newRevRows, cadRows, dueRows, ontimeRows, emailRows, historyRows, bobRows, q2DomoBoqRows, skippedRows, bobDetRows, bobAdjRows, qaMcRows, qaSSRows, mcRows, bcRows, churnAlertRows, q3BobCurRows, q3SuppRows, sfCurRows, sfBoqRows, cerAssignedRows, cerCompletedRows, fiRawRows, sccChurnRows, billingDetailRows, billingRosterRows, billingSummaryRows, billingMovementRows, talkTimeRows, noActivityRows, q3FinalRows, keapDetailRows, keapIdcRows, keapSummaryRows]) => {
        latestEmail   = emailRows;
        latestCad          = cadRows;
        latestDue          = dueRows;
        latestOntime       = ontimeRows;
        latestHistory      = historyRows;
        latestSkipped      = skippedRows;
        latestCadenceFull  = cadenceFullRows||[];
        setCadenceFull(latestCadenceFull);
        setCerAssigned((cerAssignedRows||[]).map(normalizeCerRow));
        setCerCompleted((cerCompletedRows||[]).map(normalizeCerRow));
        try { setSccChurn(mapSCCChurn(sccChurnRows||[])); } catch(e) { console.error("mapSCCChurn failed:", e); setSccChurn([]); }
        try { setFiRows(mapFI(fiRawRows||[])); } catch(e) { console.error("mapFI failed:", e); setFiRows([]); }
        try { setSfBobLive(buildSFBobRows(sfBoqRows||[], sfCurRows||[])); } catch(e) { console.error("buildSFBobRows failed:", e); setSfBobLive([]); }
        setSfCurRaw(sfCurRows||[]);
        setBillingDetailRaw([...(billingDetailRows||[]), ...(keapDetailRows||[])]);
        setBillingRosterRaw(billingRosterRows||[]);
        setBillingSummaryRaw([...(billingSummaryRows||[]), ...(keapSummaryRows||[])]);
        const keapMov = buildKeapMovement(keapIdcRows, keapSummaryRows);
        setBillingMovementRaw([...(billingMovementRows||[]), ...keapMov]);
        setKeapIdcDiag({...describeKeapIdc(keapIdcRows), derived: keapMov.derived||[]});
        setTalkTimeRaw(talkTimeRows||[]);
        setNoActivityRaw(noActivityRows||[]);
        setQ3FinalRaw(q3FinalRows||[]);
        latestBob         = bobRows;
        latestBobDet      = bobDetRows||[];
        latestBobAdj      = bobAdjRows||[];
        latestCalls       = callRows||[];
        latestQaMc        = qaMcRows||[];
        latestQaSs        = qaSSRows||[];
        latestMcChurn     = mcRows;
        latestBcChurn     = bcRows;
        latestChurnAlerts = churnAlertRows;
        latestRevRows = revRows||[]; latestNewRevRows = newRevRows||[];
        setNewRevDiag(summarizeNewRevenue(newRevRows||[]));
        const mergedRevRows = [...(revRows||[]), ...translateNewRevenueForm(newRevRows||[])];
        setRawRev(mergedRevRows);
        let rev, email, cad, due, ontime, skipped, built;
        try { rev     = mapRev(mergedRevRows); }     catch(e) { console.error("mapRev failed:", e); rev = {}; }
        try { email   = mapEmail(emailRows); } catch(e) { console.error("mapEmail failed:", e); email = {}; }
        try { cad     = mapCadence(cadRows); } catch(e) { console.error("mapCadence failed:", e); cad = []; }
        try { due     = mapDue(dueRows); }     catch(e) { console.error("mapDue failed:", e); due = []; }
        try { ontime  = mapOnTime(ontimeRows); } catch(e) { console.error("mapOnTime failed:", e); ontime = {}; }
        try { setOnTimeByAccount(mapOnTimeByAccount(ontimeRows)); } catch(e) { console.error("mapOnTimeByAccount failed:", e); setOnTimeByAccount({}); }
        try { skipped = mapSkipped(skippedRows); } catch(e) { console.error("mapSkipped failed:", e); skipped = {}; }
        try { built   = buildCSMs(rev, email, cad, due, ontime, skipped, bobRaw, mapChurn(mcRows), mapChurn(bcRows), mapBobDet(bobDetRows||[]), mapBobAdj(bobAdjRows||[])); }
        catch(e) { console.error("buildCSMs failed:", e); built = []; }
        setCSMs(built);
        setSkippedCSMs(built.filter(c=>c.skippedCount>0).sort((a,b)=>b.skippedCount-a.skippedCount));
        setBobRaw(mapBob(bobRows));
        if (bobDetRows&&bobDetRows.length>0) setLiveBobDet(mapBobDet(bobDetRows));
        if (bobAdjRows&&bobAdjRows.length>0) setBobAdj(mapBobAdj(bobAdjRows));
        if (callRows&&callRows.length>0) { setCallData(mapCalls(callRows)); setCallRaw(callRows); }
        if (qaMcRows&&qaMcRows.length>0) setQamc(mapQA(qaMcRows,"mc"));
        if (qaSSRows&&qaSSRows.length>0) setQass(mapQA(qaSSRows,"ss"));
        setMcChurn(mapChurn(mcRows));
        setBcChurn(mapChurn(bcRows));
        setChurnAlerts(mapChurnAlerts(churnAlertRows));
        setHistory(mapHistory(historyRows));
        if (q3BobCurRows&&q3BobCurRows.length>0) setQ3BobCur(q3BobCurRows);
        if (domoBoqRows&&domoBoqRows.length>0) setDomoBoq(domoBoqRows);
        if (q3SuppRows&&q3SuppRows.length>0) setQ3Supp(q3SuppRows);
        if (q2DomoBoqRows&&q2DomoBoqRows.length>0) setQ2DomoBoq(q2DomoBoqRows);
        setUpdatedAt(new Date().toLocaleTimeString());
        setStatus("ok");
        console.log("Full load complete");
      });
    }

    // Revenue-only refresh — rebuildCSMs with fresh rev + cached other data
    function refreshRevenue() {
      // Each source is fetched independently; if one fails this round it keeps its last good copy instead of
      // taking the whole refresh down (before, a single failed JotForm request silently stopped all updates).
      Promise.all([fetchCSV(CSV_REV).catch(()=>null), fetchCSV(CSV_NEW_REV).catch(()=>null)]).then(([revRowsNew, newRevRowsNew]) => {
        if (revRowsNew===null && newRevRowsNew===null) { console.warn("Revenue refresh: both sources failed, keeping previous data"); return; }
        const revRows = revRowsNew!==null ? revRowsNew : latestRevRows;
        const newRevRows = newRevRowsNew!==null ? newRevRowsNew : latestNewRevRows;
        latestRevRows = revRows; latestNewRevRows = newRevRows;
        setNewRevDiag(summarizeNewRevenue(newRevRows));
        const mergedRevRows = [...(revRows||[]), ...translateNewRevenueForm(newRevRows||[])];
        setRawRev(mergedRevRows);
        const rev     = mapRev(mergedRevRows);
        const email   = mapEmail(latestEmail);
        const cad     = mapCadence(latestCad);
        const due     = mapDue(latestDue);
        const ontime  = mapOnTime(latestOntime);
        const skipped = mapSkipped(latestSkipped);
        const built   = buildCSMs(rev, email, cad, due, ontime, skipped, bobRaw, mapChurn(latestMcChurn), mapChurn(latestBcChurn), latestBobDet||{}, latestBobAdj||{});
        setCSMs(built);
        setSkippedCSMs(built.filter(c=>c.skippedCount>0).sort((a,b)=>b.skippedCount-a.skippedCount));
        setUpdatedAt(new Date().toLocaleTimeString());
        console.log("Revenue refreshed at", new Date().toLocaleTimeString());
      }).catch(err => console.warn("Revenue refresh failed:", err));
    }

    loadAll().catch(err => {
      console.error("Sheet load error:", err);
      setStatus("error");
    });

    // Poll revenue every 2 minutes (JotForm syncs live)
    const revInterval = setInterval(refreshRevenue, 2 * 60 * 1000);
    return () => clearInterval(revInterval);
  }, [unlocked]);

  // Build rich data context scoped to current filter
  // getDet available at App level for buildContext and DigestView
  const getDet = n => liveBobDet[n]||liveBobDet[norm(n)]||BOB_DETAIL[n]||BOB_DETAIL[norm(n)]||{};

  function buildContext() {
    const lines = [];
    const scope = filterCSM ? "CSM" : filterCoach ? "coach_team" : filterManager ? "manager_org" : "full_team";

    // mcChurn/bcChurn are {name: {canceled, accts}} objects — NOT arrays
    const getMc = n => { const k=Object.keys(mcChurn).find(k=>norm(k)===n||k===n); return k?mcChurn[k]:null; };
    const getBc = n => { const k=Object.keys(bcChurn).find(k=>norm(k)===n||k===n); return k?bcChurn[k]:null; };
    const getBob = n => {
      if (!bobRaw||!bobRaw.bob) return null;
      const k=Object.keys(bobRaw.bob).find(k=>norm(k)===n||k===n);
      return k?bobRaw.bob[k]:null;
    };
    const hasChurn = n => { const m=getMc(n),b=getBc(n); return (m&&m.canceled>0)||(b&&b.canceled>0); };

    // Calls — none of the scopes below had any call-completion data at all
    // until now (revenue, cadence, and BoB were covered, but actual calls
    // were completely missing). Month-to-date, matching how a coach would
    // naturally compare "calls done" against a talk-time report for the
    // same span. callData is keyed by day as "YYYY-MM-DD", so a plain
    // string comparison against the 1st of the month works correctly.
    const monthStartStr = (() => {
      const d = new Date(); d.setDate(1);
      return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-01";
    })();
    const resolveCallKey = n => callData[n] ? n : Object.keys(callData).find(k=>norm(k)===n) || n;
    const getCallStatsThisMonth = csmName => {
      const key = resolveCallKey(csmName);
      let completed=0, noShow=0, cancelled=0, scheduled=0;
      Object.entries(callData[key]||{}).forEach(([day, svcs]) => {
        if (day < monthStartStr) return;
        Object.values(svcs).forEach(d => { completed+=(d.completed||0); noShow+=(d.noShow||0); cancelled+=(d.cancelled||0); scheduled+=(d.scheduled||0); });
      });
      return {completed, noShow, cancelled, scheduled, total: completed+noShow+cancelled+scheduled};
    };
    // Yesterday specifically — the MTD figure above can't answer "how did
    // they do yesterday", which is a completely reasonable, common
    // question a coach would ask. callData day keys are "YYYY-MM-DD",
    // matching this exact-match lookup rather than a range comparison.
    // Computed per-CSM in their own region's timezone (see getNowForCsm) —
    // confirmed as a real issue: a call an ANZ CSM made on their own
    // "yesterday" could still land in "today" from a US/DR viewer's
    // perspective, since Australia is 14-16 hours ahead depending on DST.
    const getCallStatsYesterday = csmName => {
      const key = resolveCallKey(csmName);
      const d = getNowForCsm(csmName); d.setDate(d.getDate()-1);
      const yesterdayStr = d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
      let completed=0, noShow=0, cancelled=0, scheduled=0;
      Object.values((callData[key]||{})[yesterdayStr]||{}).forEach(d => { completed+=(d.completed||0); noShow+=(d.noShow||0); cancelled+=(d.cancelled||0); scheduled+=(d.scheduled||0); });
      return {completed, noShow, cancelled, scheduled, total: completed+noShow+cancelled+scheduled};
    };
    // Talk Time — separate source entirely (daily-overwrite sheet, not
    // callData), also completely missing from every scope until now.
    // talkTimeMapped holds per-day records already (see mapTalkTime), so
    // both "yesterday" and "month to date" can be computed directly here
    // without needing yet another aggregation pass elsewhere. Deliberately
    // NOT using getNowForCsm here (unlike getCallStatsYesterday above) —
    // this report can genuinely lag a day behind a CSM's own "today" since
    // it's a daily overwrite, so shifting the boundary to their timezone
    // can point at a day that hasn't been reported yet, hiding real data
    // that's sitting one day earlier under the report's own dates.
    const fmtHMShort = sec => { const h=Math.floor(sec/3600), m=Math.floor((sec%3600)/60); return h+"h "+m+"m"; };
    const getTalkTimeFor = (csmName, period) => {
      const csmNorm = norm(csmName) || csmName;
      const viewerNow = new Date();
      const dayTest = period==="yesterday"
        ? d => d.toDateString() === new Date(viewerNow.getFullYear(), viewerNow.getMonth(), viewerNow.getDate()-1).toDateString()
        : d => d.getFullYear()===viewerNow.getFullYear() && d.getMonth()===viewerNow.getMonth();
      let seconds=0, accepted=0, days=0;
      talkTimeMapped.forEach(rec => {
        if (rec.csm !== csmNorm) return;
        if (!dayTest(rec.date)) return;
        seconds += rec.seconds; accepted += rec.accepted;
        if (rec.seconds>0) days++;
      });
      return {seconds, accepted, days};
    };

    // Urgent Fulfillment Items — completely missing from every scope until
    // now. fiRows is already mapped (see mapFI), so this reuses the exact
    // same fiIsUrgent() the FI tab itself uses, and the exact same
    // norm()-based name matching already fixed there (a raw fiOwner can
    // carry an aliased spelling that doesn't match the roster's canonical
    // form directly).
    const getUrgentFIsFor = csmName => {
      const csmNorm = norm(csmName) || csmName;
      const matches = (fiRows||[]).filter(r => {
        const fiN = norm(r.fiOwner)||r.fiOwner, ofN = norm(r.ofOwner)||r.ofOwner;
        return (fiN===csmNorm || ofN===csmNorm) && typeof fiIsUrgent==="function" && fiIsUrgent(r);
      });
      const website = matches.filter(r=>r.fiType==="Website FI").length;
      const social = matches.filter(r=>r.fiType==="Social FI").length;
      return {total: matches.length, website, social, items: matches};
    };
    // Cadence completed yesterday — reuses the exact same daily map already
    // built for "Did I win yesterday?" on My Dashboard, rather than a new
    // pass over cadenceFull here.
    const cadenceDailyMap = buildCadenceDailyMap(cadenceFull);
    const yesterdayKey = dayKeyOffset(1);
    const getCadenceYesterday = csmName => getCadenceDayResult(csmName, cadenceDailyMap, yesterdayKey);
    // A rough "how much non-call time did they have" comparison, exactly
    // as described: talk time against a standard workday, not a precise
    // admin-time measurement — just a reference point for the AI to reason
    // against rather than treating call volume alone as "how busy."
    const WORKDAY_SECONDS = 8*3600;
    const estAdminTime = talkSeconds => Math.max(0, WORKDAY_SECONDS - talkSeconds);

    // ── SINGLE CSM ──────────────────────────────────────────────────
    if (scope === "CSM") {
      const c = csms.find(x=>x.name===filterCSM);
      if (!c) return { scope, text: "No data found for "+filterCSM };
      const info = lk(c.name)||{};
      const coach = COACHES.find(x=>x.e===(info.c||c.coach));
      const det = getDet(c.name)||{};
      const bb = billingBobByCsm[norm(c.name)||c.name] || billingBobByCsm[c.name] || null;
      const mc = getMc(c.name);
      const bc = getBc(c.name);

      lines.push("=== CSM PROFILE ===");
      lines.push("Name: "+c.name);
      lines.push("Coach: "+(coach?coach.n:"Unknown")+" | Team: "+(info.t||"Unknown")+" | Tier: "+(info.r||"Unknown"));
      lines.push("");
      lines.push("=== CADENCE & ENGAGEMENT ===");
      lines.push("Cadence completion: "+(c.cadCount>0?pp(c.cadPct)+" ("+c.cadCount+" tasks)":"No data"));
      lines.push("On-time tasks: "+(c.otTotal>=3?pp(c.otPct)+" ("+c.otOnTime+"/"+c.otTotal+" on time)":"Insufficient data"));
      lines.push("Overdue tasks: "+(c.overdueCount>0?c.overdueCount+" overdue":"None"));
      lines.push("Email: "+(c.sent>0?c.sent+" sent · "+pp(c.openRate)+" open rate · "+pp(c.replyRate)+" reply rate":"No email activity"));
      if (c.skippedCount>0) lines.push("Skipped cadences: "+c.skippedCount+(c.skippedFourthCount>0?", "+c.skippedFourthCount+" at 4th reschedule":""));
      if (c.skippedAccts&&c.skippedAccts.length>0) lines.push("Skipped accounts: "+c.skippedAccts.slice(0,5).map(a=>a.n).join(", "));
      lines.push("");
      lines.push("=== CALLS ===");
      const csmCalls = getCallStatsThisMonth(c.name);
      lines.push("Month to date — "+(csmCalls.total>0
        ? "Completed: "+csmCalls.completed+" | No-shows: "+csmCalls.noShow+" | Cancelled: "+csmCalls.cancelled+" | Scheduled (upcoming): "+csmCalls.scheduled
        : "No call activity recorded this month"));
      const csmCallsYest = getCallStatsYesterday(c.name);
      lines.push("Yesterday — "+(csmCallsYest.total>0
        ? "Completed: "+csmCallsYest.completed+" | No-shows: "+csmCallsYest.noShow+" | Cancelled: "+csmCallsYest.cancelled+" | Scheduled: "+csmCallsYest.scheduled
        : "No calls recorded"));
      lines.push("");
      lines.push("=== TALK TIME ===");
      const csmTalkYest = getTalkTimeFor(c.name, "yesterday");
      const csmTalkMonth = getTalkTimeFor(c.name, "thisMonth");
      lines.push("Yesterday — "+(csmTalkYest.seconds>0 ? fmtHMShort(csmTalkYest.seconds)+" talk time, "+csmTalkYest.accepted+" accepted calls" : "None recorded")+" | Est. non-call time: "+fmtHMShort(estAdminTime(csmTalkYest.seconds))+" (of an 8h day)");
      lines.push("Month to date — "+(csmTalkMonth.seconds>0 ? fmtHMShort(csmTalkMonth.seconds)+" total across "+csmTalkMonth.days+" days, "+csmTalkMonth.accepted+" accepted calls" : "None recorded"));
      lines.push("");
      lines.push("=== FULFILLMENT ITEMS ===");
      const csmFI = getUrgentFIsFor(c.name);
      lines.push(csmFI.total>0
        ? "Urgent: "+csmFI.total+" ("+csmFI.website+" Website, "+csmFI.social+" Social) — "+csmFI.items.slice(0,5).map(r=>r.account+" ["+r.func+"]").join(", ")+(csmFI.items.length>5?" +"+(csmFI.items.length-5)+" more":"")
        : "No urgent Fulfillment Items");
      lines.push("");
      lines.push("=== CADENCE YESTERDAY ===");
      const csmCadYest = getCadenceYesterday(c.name);
      lines.push(csmCadYest.hasData
        ? csmCadYest.completed+" of "+csmCadYest.total+" completed"+(csmCadYest.items.length>0?" — left open: "+csmCadYest.items.slice(0,5).map(i=>i.account+" ("+i.touchpoint+")").join(", "):"")
        : "Nothing due yesterday");
      lines.push("");
      lines.push("=== REVENUE ===");
      lines.push("This period: "+(c.rev>0?fd(c.rev):"None")+" | MRR: "+(c.mrr>0?fd(c.mrr):"None"));
      if (c.accts&&c.accts.length>0) lines.push("Accounts: "+c.accts.slice(0,5).map(a=>a.b+(a.m>0?" MRR "+fd(a.m):a.o>0?" OTR "+fd(a.o):"")).join(", "));
      lines.push("");
      lines.push("=== BOOK OF BUSINESS (Q3, billing-based) ===");
      if (bb) {
        lines.push("BOQ: "+fd(bb.boq)+" | Current (paced): "+fd(bb.current)+" | QTD confirmed: "+fd(bb.qtdCurrent)+" | Net: "+(bb.net!=null?(bb.net>0?"+":"")+fd(bb.net):"n/a")+" | QTD Retention: "+(bb.qtdRet!=null?pp(bb.qtdRet):"n/a")+" | Paced Retention: "+(bb.pacedRet!=null?pp(bb.pacedRet):"n/a"));
        lines.push("Accounts: "+bb.accts+" | Increases: "+bb.increaseCount+" | Decreases: "+bb.decreaseCount+" | Lost: "+bb.cancelledCount+" | Added: "+bb.addedCount+(bb.pacingCount>0?" | On pacing (unbilled this month): "+bb.pacingCount+" ("+fd(bb.pacingDollars)+")":""));
      } else {
        lines.push("No Q3 billing-based BoB data found for this CSM.");
      }
      if ((det.i||[]).length>0) lines.push("Billing increases ("+det.i.length+"): "+det.i.map(x=>(x.a||x.e)+" "+x.l+" +"+fd(x.n)).join(", "));
      if ((det.d||[]).length>0) lines.push("Billing decreases ("+det.d.length+"): "+det.d.map(x=>(x.a||x.e)+" "+x.l+" "+fd(x.n)).join(", "));
      if (mc&&mc.canceled>0) lines.push("MC churn ("+mc.canceled+"): "+(mc.accts||[]).slice(0,5).join(", "));
      if (bc&&bc.canceled>0) lines.push("BC churn ("+bc.canceled+"): "+(bc.accts||[]).slice(0,5).join(", "));
      if (!hasChurn(c.name)&&!(det.d||[]).length) lines.push("No churn or billing decreases this period.");
      lines.push("");

      lines.push("=== FULFILLMENT ITEMS ===");
      const fiSrc = fiRows || [];
      const myFIs = fiSrc.filter(r => r.fiOwner===c.name || r.ofOwner===c.name || norm(r.fiOwner)===c.name || norm(r.ofOwner)===c.name);
      if (myFIs.length>0) {
        const urgent = myFIs.filter(r=>typeof fiIsUrgent==="function"&&fiIsUrgent(r));
        lines.push("Total open: "+myFIs.length+" ("+myFIs.filter(r=>r.fiType==="Social FI").length+" Social, "+myFIs.filter(r=>r.fiType==="Website FI").length+" Website)");
        if (urgent.length>0) {
          lines.push("🚨 URGENT ("+urgent.length+"): "+urgent.slice(0,8).map(r=>r.account+" — "+r.func+(r.func!=="Unengaged"?" "+r.aging.toFixed(1)+"d":"")).join("; "));
        } else {
          lines.push("No items currently past their function's SLA.");
        }
      } else {
        lines.push("No Fulfillment Items currently assigned.");
      }
      lines.push("");

      lines.push("=== CLIENT ENGAGEMENT ROADMAPS (Q3) ===");
      const myCerA = (cerAssigned||[]).filter(r => {
        const owner = String(r["Client Engagement Roadmap: Owner Name"]||"").trim();
        return owner===c.name || norm(owner)===c.name;
      });
      if (myCerA.length>0) {
        const statusCounts = {};
        myCerA.forEach(r => { const s=String(r["Status"]||"Unknown").trim(); statusCounts[s]=(statusCounts[s]||0)+1; });
        lines.push("Assigned this quarter: "+myCerA.length+" ("+Object.entries(statusCounts).map(([s,n])=>n+" "+s).join(", ")+")");
      } else {
        lines.push("No CER data found for this CSM.");
      }
      lines.push("");

    // ── COACH TEAM ──────────────────────────────────────────────────
    } else if (scope === "coach_team") {
      const coach = COACHES.find(c=>c.e===filterCoach);
      lines.push("=== TEAM OVERVIEW: "+coach.n+" ("+coach.t+") ===");
      lines.push("CSM Count: "+filteredCSMs.length);
      lines.push("");
      filteredCSMs.forEach(c=>{
        const bb = billingBobByCsm[norm(c.name)||c.name] || billingBobByCsm[c.name] || null;
        const mc = getMc(c.name);
        const bc = getBc(c.name);
        const det = getDet(c.name)||{};
        lines.push("── "+c.name);
        lines.push("   Revenue: "+(c.rev>0?fd(c.rev):"none")+" | Email open: "+(c.sent>0?pp(c.openRate):"n/a")+" | On-time: "+(c.otTotal>=3?pp(c.otPct):"n/a")+" | Overdue: "+(c.overdueCount||0));
        const csmCalls = getCallStatsThisMonth(c.name);
        lines.push("   Calls (MTD): "+(csmCalls.total>0?csmCalls.completed+" completed, "+csmCalls.noShow+" no-show, "+csmCalls.scheduled+" scheduled":"none recorded"));
        const csmCallsYest = getCallStatsYesterday(c.name);
        const csmTalkYest = getTalkTimeFor(c.name, "yesterday");
        lines.push("   Yesterday: "+(csmCallsYest.total>0?csmCallsYest.completed+" completed, "+csmCallsYest.noShow+" no-show, "+csmCallsYest.scheduled+" scheduled":"no calls recorded")+" | Talk time: "+(csmTalkYest.seconds>0?fmtHMShort(csmTalkYest.seconds)+" ("+csmTalkYest.accepted+" accepted)":"none recorded")+" | Est. non-call time: "+fmtHMShort(estAdminTime(csmTalkYest.seconds))+" (of an 8h day)");
        const csmCadYest = getCadenceYesterday(c.name);
        lines.push("   Cadence yesterday: "+(csmCadYest.hasData?csmCadYest.completed+"/"+csmCadYest.total+" completed"+(csmCadYest.items.length>0?" ("+csmCadYest.items.length+" left open)":""):"nothing due"));
        const csmFI = getUrgentFIsFor(c.name);
        if (csmFI.total>0) lines.push("   ⚠ Urgent FIs: "+csmFI.total+" ("+csmFI.website+" Website, "+csmFI.social+" Social) — "+csmFI.items.slice(0,3).map(r=>r.account).join(", ")+(csmFI.items.length>3?" +"+(csmFI.items.length-3)+" more":""));
        lines.push("   Cadence: "+(c.cadCount>0?pp(c.cadPct):"n/a")+" | BOB net: "+(bb&&bb.net!=null?(bb.net>0?"+":"")+fd(bb.net):"n/a")+" | QTD Retention: "+(bb&&bb.qtdRet!=null?pp(bb.qtdRet):"n/a")+(bb&&bb.pacingCount>0?" (⏳ "+bb.pacingCount+" on pacing)":""));
        if (c.skippedCount>0) lines.push("   ⚠ "+c.skippedCount+" skipped"+(c.skippedFourthCount>0?", "+c.skippedFourthCount+" at 4th reschedule":""));
        const churnCount=((mc&&mc.canceled)||0)+((bc&&bc.canceled)||0);
        if (churnCount>0) lines.push("   ⚠ Churn: "+churnCount+" account(s)"+(mc&&mc.accts.length?" MC: "+mc.accts.slice(0,2).join(", "):""));
        if ((det.d||[]).length>0) lines.push("   ↓ "+det.d.length+" billing decrease(s)");
        lines.push("");
      });

    // ── MANAGER ORG ─────────────────────────────────────────────────
    } else if (scope === "manager_org") {
      const mgr = MANAGERS.find(m=>m.id===filterManager);
      lines.push("=== ORG OVERVIEW: "+mgr.n+" ===");
      const mgrCoaches = COACHES.filter(c=>mgr.coaches.includes(c.e));
      mgrCoaches.forEach(coach=>{
        const team = csms.filter(c=>(lk(c.name)&&lk(c.name).c===coach.e)||c.coach===coach.e);
        const totRev = team.reduce((s,c)=>s+c.rev,0);
        const otTeam = team.filter(c=>c.otTotal>=3);
        const avgOT = otTeam.length?otTeam.reduce((s,c)=>s+c.otPct,0)/otTeam.length:null;
        const churnCSMs = team.filter(c=>hasChurn(c.name));
        const skipCSMs = team.filter(c=>c.skippedCount>0);
        const teamCalls = team.reduce((s,c)=>{ const cc=getCallStatsThisMonth(c.name); return s+cc.completed; },0);
        const teamCallsYest = team.reduce((s,c)=>{ const cc=getCallStatsYesterday(c.name); return s+cc.completed; },0);
        const teamTalkYest = team.reduce((s,c)=>{ const tt=getTalkTimeFor(c.name, "yesterday"); return s+tt.seconds; },0);
        lines.push("COACH: "+coach.n+" ("+coach.t+") — "+team.length+" CSMs");
        lines.push("  Revenue: "+fd(totRev)+" | Avg on-time: "+(avgOT!=null?pp(avgOT):"n/a")+" | Calls completed MTD: "+teamCalls);
        lines.push("  Yesterday — Calls completed: "+teamCallsYest+" | Talk time: "+fmtHMShort(teamTalkYest));
        lines.push("  CSMs with churn: "+churnCSMs.length+" | CSMs with skipped cadences: "+skipCSMs.length);
        lines.push("");
      });

    // ── FULL TEAM ────────────────────────────────────────────────────
    } else {
      lines.push("=== FULL TEAM OVERVIEW — THRYV CSM ORG ===");
      lines.push("Total CSMs: "+csms.length);
      lines.push("");
      COACHES.forEach(coach=>{
        const team = csms.filter(c=>(lk(c.name)&&lk(c.name).c===coach.e)||c.coach===coach.e);
        const totRev = team.reduce((s,c)=>s+c.rev,0);
        const cadTeam = team.filter(c=>c.cadCount>0);
        const avgCad = cadTeam.length?cadTeam.reduce((s,c)=>s+c.cadPct,0)/cadTeam.length:null;
        const otTeam = team.filter(c=>c.otTotal>=3);
        const avgOT = otTeam.length?otTeam.reduce((s,c)=>s+c.otPct,0)/otTeam.length:null;
        const churnCSMs = team.filter(c=>hasChurn(c.name));
        const skipCSMs = team.filter(c=>c.skippedCount>0);
        const lowCad = cadTeam.filter(c=>c.cadPct<0.9);
        const teamCalls = team.reduce((s,c)=>{ const cc=getCallStatsThisMonth(c.name); return s+cc.completed; },0);
        const teamCallsYest = team.reduce((s,c)=>{ const cc=getCallStatsYesterday(c.name); return s+cc.completed; },0);
        const teamTalkYest = team.reduce((s,c)=>{ const tt=getTalkTimeFor(c.name, "yesterday"); return s+tt.seconds; },0);
        lines.push("COACH: "+coach.n+" ("+coach.t+") — "+team.length+" CSMs");
        lines.push("  Revenue: "+fd(totRev)+" | Cadence avg: "+(avgCad!=null?pp(avgCad):"n/a")+" | On-time avg: "+(avgOT!=null?pp(avgOT):"n/a")+" | Calls completed MTD: "+teamCalls);
        lines.push("  Yesterday — Calls completed: "+teamCallsYest+" | Talk time: "+fmtHMShort(teamTalkYest));
        lines.push("  CSMs needing cadence help ("+lowCad.length+"): "+(lowCad.map(c=>c.name).join(", ")||"none"));
        lines.push("  CSMs with churn: "+churnCSMs.length+" | CSMs with skips: "+skipCSMs.length);
        lines.push("");
      });
    }

    return { scope, text: lines.join("\n") };
  }

  function openAI() {
    setAiOpen(true);
    setAiResponse("");
    setAiQuestion("");
    setAiCustom("");
  }

  // Build prompt and open Claude.ai in a new tab with it pre-copied to clipboard
  async function runAI(questionType) {
    let scope = "CSM", ctx = "";
    try {
      const result = buildContext();
      scope = result.scope;
      ctx = result.text;
    } catch(e) {
      console.error("buildContext error:", e);
      ctx = "Error loading context: " + e.message;
    }

    const isMe = scope === "CSM"; // whoever is asking is looking at their OWN data, not someone else's

    const scopeLabel = scope==="CSM" ? "this CSM ("+filterCSM+")"
      : scope==="coach_team" ? "this coaching team"
      : scope==="manager_org" ? "this manager's org"
      : "the full CSM team";

    // Voice: when someone is looking at their own individual scope, address
    // them directly ("you") rather than talking ABOUT them in third person to
    // an implied manager. Every other scope keeps the original manager-facing framing.
    const you = isMe ? "you" : "this CSM";
    const your = isMe ? "your" : "their";
    const audience = isMe ? "You are an expert CSM coaching advisor at Thryv, a SaaS company, talking directly to a CSM about their own performance."
                           : "You are an expert CSM coaching advisor at Thryv, a SaaS company. You have been given performance data for "+scopeLabel+".";

    const prompts = {
      coaching: isMe ?
`${audience}
Give ${you} sharp, actionable guidance ${you} can use immediately.
Format your response with clear sections:
1. ✅ STRENGTHS — what's going well (be specific, cite numbers)
2. 🎯 TOP PRIORITIES — 2-3 focus areas, framed as things ${you} should work on
3. ⚡ THIS WEEK'S ACTION ITEMS — concrete next steps ${you} can take
4. 🚩 RED FLAGS — anything that needs urgent attention
Address ${you} directly as "you." Be specific — use the actual numbers from the data. Keep it under 400 words.

Here is the data:

${ctx}` :
`You are an expert CSM coaching advisor at Thryv, a SaaS company. You have been given performance data for ${scopeLabel}.
Give a manager sharp, actionable coaching guidance they can use immediately.
Format your response with clear sections:
1. ✅ STRENGTHS — what's going well (be specific, cite numbers)
2. 🎯 TOP COACHING PRIORITIES — 2-3 focus areas with specific talking points for the next 1:1
3. ⚡ THIS WEEK'S ACTION ITEMS — concrete next steps (who does what by when)
4. 🚩 RED FLAGS — anything that needs urgent attention
Be direct and specific. Use the actual names and numbers from the data. Keep it under 400 words.

Here is the data:

${ctx}`,

      churn: isMe ?
`${audience}
Look at ${your} book of business and flag retention risk.
Format your response with clear sections:
1. 🔴 HIGH RISK — accounts with active churn or billing decreases in ${your} book (cite EIDs and amounts)
2. 🟡 WATCH LIST — early warning signs in ${your} accounts (low retention %, declining engagement)
3. 💬 WHAT TO SAY — specific talking points ${you} can use to save at-risk accounts
4. 📋 THIS WEEK — concrete steps ${you} should take
Address ${you} directly as "you." Be specific with account IDs and dollar amounts. Under 400 words.

Here is the data:

${ctx}` :
`You are an expert CSM retention analyst at Thryv, a SaaS company. You have been given BOB and churn data for ${scopeLabel}.
Identify churn risk and give a manager concrete retention guidance.
Format your response with clear sections:
1. 🔴 HIGH RISK — accounts or CSMs with active churn or billing decreases (cite EIDs and amounts)
2. 🟡 WATCH LIST — early warning signs (skipped cadences, low retention %, declining engagement)
3. 💬 RETENTION TALKING POINTS — specific things to say/do to save at-risk accounts
4. 📋 IMMEDIATE ACTIONS — what the manager or CSM should do this week
Be specific with account IDs and dollar amounts. Under 400 words.

Here is the data:

${ctx}`,

      revenue: isMe ?
`${audience}
Look at ${your} revenue and book of business, and surface growth opportunities ${you} can act on.
Format your response with clear sections:
1. 💰 CURRENT SNAPSHOT — summarize what's happening in ${your} book (revenue, MRR, increases)
2. 🚀 BEST OPPORTUNITIES — which of ${your} accounts have the most upside and why
3. 🎯 TALKING POINTS — specific products or conversations to have (SEO, Thryv Leads, Social, etc.)
4. 📋 THIS WEEK — 3 concrete things ${you} can do to move the number
Address ${you} directly as "you." Cite actual account names and dollar amounts where available. Under 400 words.

Here is the data:

${ctx}` :
`You are an expert CSM revenue growth advisor at Thryv, a SaaS company. You have been given revenue and BOB data for ${scopeLabel}.
Surface upsell and expansion opportunities and give a manager a growth plan.
Format your response with clear sections:
1. 💰 CURRENT REVENUE SNAPSHOT — summarize what's happening (total, MRR, OTR, billing increases)
2. 🚀 BEST EXPANSION OPPORTUNITIES — which accounts or CSMs have the most upside and why
3. 🎯 UPSELL TALKING POINTS — specific products or conversations to have (SEO, Thryv Leads, Social, etc.)
4. 📋 THIS WEEK'S REVENUE ACTIONS — 3 concrete things to do to move the number
Cite actual account names or EIDs and dollar amounts where available. Under 400 words.

Here is the data:

${ctx}`,

      today:
`${audience}
Look across everything on ${your} plate right now — cadence touchpoints, calls, and Fulfillment Items — and tell ${you} exactly what to work on today, in priority order.
Format your response with clear sections:
1. 🔥 DO THESE FIRST — anything urgent (overdue cadence, 🚨-flagged Fulfillment Items, at-risk accounts) — be specific about which account and why it's urgent
2. 📞 CALLS & CADENCE — what's due and roughly how much time it'll take
3. ✅ IF YOU HAVE TIME LEFT — lower-priority items worth chipping away at
Address ${you} directly as "you." Be concrete — name specific accounts, not categories. Keep it under 350 words.

Here is the data:

${ctx}`,

      fi_status:
`${audience}
Look specifically at ${your} Fulfillment Items and give ${you} a clear picture of where things stand.
Format your response with clear sections:
1. 🚨 URGENT — every item currently past its function's SLA (or in Unengaged), with the account name and how overdue it is
2. 📊 OVERALL PICTURE — how ${your} Social vs Website FI split looks, and whether things are generally moving or stuck
3. 🎯 WHAT TO DO FIRST — a priority order for tackling the urgent ones today
Address ${you} directly as "you." Be specific with account names. If nothing is urgent, say so plainly and confirm what's still open. Under 350 words.

Here is the data:

${ctx}`,

      goals:
`${audience}
Look at ${your} Client Engagement Roadmap progress and retention numbers for Q3, and give ${you} an honest read on how ${you}'re tracking.
Format your response with clear sections:
1. 📊 WHERE YOU STAND — CER completion so far vs. what's still assigned/in progress, and current retention %
2. ⚠️ AT RISK — anything that looks behind pace or likely to slip before quarter end
3. 🎯 WHAT WOULD MOVE THE NEEDLE — 2-3 concrete things ${you} could prioritize to finish Q3 strong
Address ${you} directly as "you." Be specific with numbers. If data is too sparse to assess pace, say so rather than guessing. Under 350 words.

Here is the data:

${ctx}`,

      custom:
`You are an expert CSM coaching and retention advisor at Thryv, a SaaS company. You have been given performance data for ${scopeLabel}.
Answer the question below directly and concisely, drawing on the data provided.
Be specific — cite actual names, numbers, and account IDs. Avoid generic advice.
Keep your response under 350 words.

Here is the data:

${ctx}

My question: ${aiCustom}`,
    };

    const fullPrompt = prompts[questionType] || prompts.coaching;

    // Copy prompt to clipboard — always show confirmation even if clipboard fails
    let copied = false;
    try {
      await navigator.clipboard.writeText(fullPrompt);
      copied = true;
    } catch(e) {
      try {
        const el = document.createElement("textarea");
        el.value = fullPrompt;
        el.style.position = "fixed"; el.style.opacity = "0";
        document.body.appendChild(el);
        el.focus(); el.select();
        copied = document.execCommand("copy");
        document.body.removeChild(el);
      } catch(e2) { console.error("Clipboard fallback failed:", e2); }
    }

    setAiQuestion(questionType);
    setAiResponse(copied ? "__copied__" : "__manual__");
  }

  if (!unlocked) return <PinLock onUnlock={user=>{
    setUnlocked(true);
    setUserSession(user);
    // Check for deep link tab param (e.g. ?tab=digest from email)
    const _urlTab = new URLSearchParams(window.location.search).get("tab");
    const _validTabs = ["coaching","digest","revenue","bob","leaderboard","calls","cers","trends","mydash","capacity","fi","cadence"];
    if (_urlTab && _validTabs.includes(_urlTab)) setTab(_urlTab);
    else setTab("coaching");
    // Auto-filter to this CSM if role=csm. Normalize via norm() first — a
    // login credential's stored name isn't guaranteed to match the
    // canonical roster name used everywhere else in the data pipeline (e.g.
    // MJ Brielmann's credential says "Merve (MJ) Brielmann", but every data
    // source resolves her to "MJ Brielmann"). Setting filterCSM to the raw,
    // un-normalized credential name silently breaks every exact-string
    // comparison against her data across every tab.
    if (user.role==="csm") { setFilterCSM(dispName(user.name) || user.name); setTab("mydash"); }
    // Auto-filter to coach's team if role=coach
    if (user.role==="coach") {
      // Normalize apostrophe variants (' vs \u2019 vs `) before matching — a
      // straight-vs-curly-quote mismatch between USER_CREDS and COACHES here
      // silently left filterCoach unset, which showed the ENTIRE org to a
      // coach instead of just their team (e.g. Mia O'Dirling / Mia O\u2019Dirling).
      const normApos = s => String(s||"").replace(/[\u2018\u2019\u0060]/g, "'");
      const c = COACHES.find(c=>normApos(c.n)===normApos(user.name))
        || COACHES.find(c=>c.e===COACH_VIEW_AS[String(user.name||"").toLowerCase().trim()]);
      if (c) { setFilterCoach(c.e); setTab("mydash"); }
    }
  }}/>;

  const aiLabel = filterCSM ? "🤖 AI: "+dispName(filterCSM).split(" ")[0]
    : filterCoach ? "🤖 AI: "+COACHES.find(c=>c.e===filterCoach).n.split(" ")[0]+"'s team"
    : filterManager ? "🤖 AI: "+MANAGERS.find(m=>m.id===filterManager).n.split(" ")[0]+"'s org"
    : "🤖 AI Coach";

  const hasData = csms.length > 0;

  // Pass selected CSM through a trick so CoachingView can access it
  const selectCSMFn = name => { setFilterCSM(name); setFilterCoach(""); };
  selectCSMFn._selected = filterCSM;

  return (
    <div style={{fontFamily:"Nunito Sans,sans-serif",background:"#F4F6FB",minHeight:"100vh",fontSize:13}}>
      {/* NAV */}
      <div style={S.nav}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"12px 24px",borderBottom:"1px solid rgba(255,255,255,.1)"}}>
          <div style={{color:"#fff",fontSize:14,fontWeight:500,display:"flex",alignItems:"center",gap:10}}>
            <img src="https://assets.thryv.com/prod/media/thryv-main-logo-white.png" alt="Thryv" style={{height:24}} onError={e=>{e.target.style.display="none";}}/>
            <div style={{width:1,height:18,background:"rgba(255,255,255,.25)"}}/>
            <span style={{color:"rgba(255,255,255,.6)",fontSize:13}}>CSM Coaching Dashboard</span>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            {status==="loading"&&<span style={{fontSize:13,padding:"4px 10px",borderRadius:20,background:"rgba(255,255,255,.1)",color:"rgba(255,255,255,.6)"}}>⟳ Loading...</span>}
            {status==="ok"&&<span style={{fontSize:13,padding:"4px 10px",borderRadius:20,background:"rgba(22,163,74,.25)",color:"#86efac"}}>✓ Updated{updatedAt?" · "+updatedAt:""}</span>}
            {status==="error"&&<span style={{fontSize:13,padding:"4px 10px",borderRadius:20,background:"rgba(220,38,38,.25)",color:"#fca5a5"}}>✗ Sync error</span>}
            <div style={{display:"flex",alignItems:"center",gap:2,background:"rgba(255,255,255,.08)",borderRadius:6,padding:"3px 6px"}}>
              <button onClick={()=>changeFontScale(-0.1)} disabled={fontScale<=0.8}
                style={{background:"none",border:"none",color:"rgba(255,255,255,.7)",fontSize:14,fontWeight:500,cursor:"pointer",padding:"2px 7px",borderRadius:4,lineHeight:1,opacity:fontScale<=0.8?0.4:1}}>A−</button>
              <span style={{fontSize:13,color:"rgba(255,255,255,.5)",minWidth:30,textAlign:"center"}}>{Math.round(fontScale*100)}%</span>
              <button onClick={()=>changeFontScale(0.1)} disabled={fontScale>=1.4}
                style={{background:"none",border:"none",color:"rgba(255,255,255,.9)",fontSize:16,fontWeight:500,cursor:"pointer",padding:"2px 7px",borderRadius:4,lineHeight:1,opacity:fontScale>=1.4?0.4:1}}>A+</button>
            </div>
                        <button onClick={()=>{
              const subject = encodeURIComponent("CSM Dashboard Feedback — "+(new Date().toLocaleDateString("en-US",{month:"short",day:"numeric",year:"numeric"})));
              const body = encodeURIComponent("Hi Jacob,\n\nHere\'s some feedback on the CSM Coaching Dashboard:\n\n[Please describe your feedback here]\n\nThanks");
              window.open("mailto:jacob.baldwin@thryv.com?subject="+subject+"&body="+body);
            }} style={{background:"transparent",border:"0.5px solid rgba(255,255,255,.35)",color:"rgba(255,255,255,.8)",fontSize:12,fontWeight:500,padding:"7px 14px",borderRadius:6,cursor:"pointer"}}>
              ✉ Feedback
            </button>
            {hasData&&<button onClick={openAI} style={{background:"#FF5000",border:"none",color:"#fff",fontSize:12,fontWeight:500,padding:"7px 14px",borderRadius:6,cursor:"pointer"}}>{aiLabel} ↗</button>}
          </div>
        </div>
        <div style={{display:"flex",alignItems:"stretch",padding:"0 24px"}}>
          {(() => {
            const allTabs = ["coaching","digest","revenue","bob","leaderboard","calls","cers","trends","mydash",...(userSession.role==="master"?["capacity"]:[]),...(canSeeSCC?["scc"]:[]),"fi","cadence","sf_cadence","no_activity"];
            const csmTabs = ["leaderboard","calls","fi","bob","cadence","no_activity","revenue","mydash"];
            // CSM nav: My Dashboard is still what they land on right after login
            // (set explicitly at login time via setTab("mydash") — unaffected by
            // this ordering), but in the tab bar itself it's placed last so their
            // working tabs (book of business, calls, cadence, revenue, etc.) lead.
            const visibleTabs = isCsmView ? csmTabs : allTabs;
            return visibleTabs.map(t => {
              if (t==="leaderboard" && !isCsmView) {
                const lbActive = tab==="leaderboard"||tab==="contests";
                return (
                  <div key={t} style={{position:"relative",display:"flex"}}>
                    <button onClick={()=>setNavMenu(m=>!m)}
                      style={{padding:"10px 18px",fontSize:13,fontWeight:500,color:lbActive?"#fff":"rgba(255,255,255,.55)",background:"transparent",border:"none",cursor:"pointer",borderBottom:lbActive?"3px solid #FF5000":"3px solid transparent",whiteSpace:"nowrap"}}>
                      Leaderboard ▾
                    </button>
                    {navMenu && <>
                      <div onClick={()=>setNavMenu(false)} style={{position:"fixed",top:0,left:0,right:0,bottom:0,zIndex:40}}/>
                      <div style={{position:"absolute",top:"100%",left:0,zIndex:50,minWidth:190,background:"#1c2347",border:"0.5px solid rgba(255,255,255,.15)",borderRadius:8,boxShadow:"0 8px 24px rgba(0,0,0,.35)",padding:4,marginTop:2}}>
                        {[["leaderboard","🏆 Leaderboard"],["contests","🎃 Contests"]].map(([k,l])=>(
                          <button key={k} onClick={()=>{setTab(k);setNavMenu(false);}}
                            style={{display:"block",width:"100%",textAlign:"left",padding:"9px 14px",fontSize:13,fontWeight:tab===k?600:500,color:tab===k?"#fff":"rgba(255,255,255,.75)",background:tab===k?"rgba(255,80,0,.25)":"transparent",border:"none",borderRadius:6,cursor:"pointer",whiteSpace:"nowrap"}}>
                            {l}
                          </button>
                        ))}
                      </div>
                    </>}
                  </div>
                );
              }
              return (
              <button key={t} onClick={()=>setTab(t)}
                style={{padding:"10px 18px",fontSize:13,fontWeight:500,color:tab===t?"#fff":"rgba(255,255,255,.55)",background:"transparent",border:"none",cursor:"pointer",borderBottom:tab===t?"3px solid #FF5000":"3px solid transparent",whiteSpace:"nowrap"}}>
                {t==="mydash"?"🏠 My Dashboard":t==="coaching"?"Coaching":t==="digest"?"📋 Daily Digest":t==="trends"?"📈 Trends":t==="calls"?"📞 Calls":t==="cers"?"📋 CERs":t==="revenue"?"💰 Revenue":t==="bob"?"📋 Book of Business":t==="capacity"?"⚡ Capacity":t==="scc"?"✍️ Strategic Content":t==="fi"?"📋 Fulfillment Items":t==="cadence"?"📅 Cadence":t==="sf_cadence"?"📅 Cadence (Salesforce)":t==="no_activity"?"🚨 No Activity":t.charAt(0).toUpperCase()+t.slice(1)}
              </button>
              );
            });
          })()}
        </div>
      </div>

      {/* FILTERS */}
      {hasData&&(
        <div style={{background:"#fff",borderBottom:"0.5px solid rgba(41,53,93,.08)",padding:"8px 24px",display:"flex",gap:8,alignItems:"center",flexWrap:"wrap"}}>
          {!isCsmView&&!isCoachView&&<select value={filterManager} onChange={e=>{setFilterManager(e.target.value);setFilterCoach("");setFilterCSM("");}}
            style={{fontSize:12,fontWeight:500,padding:"5px 10px",borderRadius:8,border:"0.5px solid "+(filterManager?"#FF5000":"rgba(41,53,93,.15)"),background:"#F4F6FB",color:filterManager?"#FF5000":"#29355D",cursor:"pointer"}}>
            <option value="">All managers</option>
            {MANAGERS.map(m=><option key={m.id} value={m.id}>{m.n}</option>)}
          </select>}
          {!isCsmView&&!isCoachView&&<select value={filterCoach} onChange={e=>{setFilterCoach(e.target.value);setFilterCSM("");setFilterManager("");}}
            style={{fontSize:12,fontWeight:500,padding:"5px 10px",borderRadius:8,border:"0.5px solid "+(filterCoach?"#FF5000":"rgba(41,53,93,.15)"),background:"#F4F6FB",color:filterCoach?"#FF5000":"#29355D",cursor:"pointer"}}>
            <option value="">All coaches</option>
            {(managerCoaches?COACHES.filter(c=>managerCoaches.includes(c.e)):COACHES).map(c=><option key={c.e} value={c.e}>{c.n}</option>)}
          </select>}
          {!isCsmView&&!isCoachView&&<select value={filterCSM} onChange={e=>{setFilterCSM(e.target.value);setFilterCoach("");setFilterManager("");}}
            style={{fontSize:12,fontWeight:500,padding:"5px 10px",borderRadius:8,border:"0.5px solid "+(filterCSM?"#FF5000":"rgba(41,53,93,.15)"),background:"#F4F6FB",color:filterCSM?"#FF5000":"#29355D",cursor:"pointer"}}>
            <option value="">All CSMs</option>
            {allCSMNames.filter(n=>{
              if(!managerCoaches&&!filterCoach) return true;
              const i=lk(n);
              if(managerCoaches&&!managerCoaches.includes(i&&i.c)) return false;
              if(filterCoach&&(i&&i.c)!==filterCoach) return false;
              return true;
            }).map(n=><option key={n} value={n}>{n}</option>)}
          </select>}
          {isCoachView&&(
            <>
              {(()=>{
                const own = COACHES.find(c=>String(c.n).replace(/[\u2018\u2019\u0060]/g,"'")===String(userSession.name).replace(/[\u2018\u2019\u0060]/g,"'"))
                  || COACHES.find(c=>c.e===COACH_VIEW_AS[String(userSession.name||"").toLowerCase().trim()]);
                const extra = own ? (COACH_EXTRA_TEAMS[own.e]||[]) : [];
                if (!own || extra.length===0) return <div style={{fontSize:13,fontWeight:600,color:"#29355D",padding:"4px 10px",borderRadius:8,background:"#F4F6FB",border:"0.5px solid rgba(41,53,93,.15)"}}>{own ? own.n : userSession.name}'s Team</div>;
                return <select value={filterCoach} onChange={e=>{setFilterCoach(e.target.value);setFilterCSM("");}}
                  style={{fontSize:13,fontWeight:600,padding:"5px 10px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.15)",background:"#F4F6FB",color:"#29355D",cursor:"pointer"}}>
                  {[own.e,...extra].map(e=>{const c=COACHES.find(x=>x.e===e); return c?<option key={e} value={e}>{c.n}'s Team</option>:null;})}
                </select>;
              })()}
              <select value={filterCSM} onChange={e=>setFilterCSM(e.target.value)}
                style={{fontSize:12,fontWeight:500,padding:"5px 10px",borderRadius:8,border:"0.5px solid "+(filterCSM?"#FF5000":"rgba(41,53,93,.15)"),background:"#F4F6FB",color:filterCSM?"#FF5000":"#29355D",cursor:"pointer"}}>
                <option value="">All my CSMs</option>
                {allCSMNames.filter(n=>{const i=lk(n);return i&&i.c===filterCoach;}).map(n=><option key={n} value={n}>{n}</option>)}
              </select>
              {filterCSM&&<span style={{background:"#FF5000",color:"#fff",fontSize:13,fontWeight:500,padding:"4px 10px",borderRadius:20,display:"inline-flex",alignItems:"center",gap:6}}>
                {dispName(filterCSM)}
                <button onClick={()=>setFilterCSM("")} style={{background:"none",border:"none",color:"rgba(255,255,255,.8)",cursor:"pointer",fontSize:14,lineHeight:1,padding:0}}>✕</button>
              </span>}
            </>
          )}
          {isCsmView&&<div style={{fontSize:13,fontWeight:600,color:"#29355D",padding:"4px 10px",borderRadius:8,background:"#F4F6FB",border:"0.5px solid rgba(41,53,93,.15)"}}>{dispName(userSession.name)}</div>}
          {!isCoachView&&!isCsmView&&(filterManager||filterCoach||filterCSM)&&(
            <span style={{background:"#FF5000",color:"#fff",fontSize:13,fontWeight:500,padding:"4px 10px",borderRadius:20,display:"inline-flex",alignItems:"center",gap:6}}>
              {dispName(filterCSM)||filterCoach&&COACHES.find(c=>c.e===filterCoach)?.n||filterManager&&MANAGERS.find(m=>m.id===filterManager)?.n}
              <button onClick={()=>{setFilterManager("");setFilterCoach("");setFilterCSM("");}} style={{background:"none",border:"none",color:"rgba(255,255,255,.8)",cursor:"pointer",fontSize:14,lineHeight:1,padding:0}}>✕</button>
            </span>
          )}
        </div>
      )}

      {/* CONTENT */}
      {status==="loading"&&!hasData&&(
        <div style={{display:"flex",alignItems:"center",justifyContent:"center",height:"60vh",flexDirection:"column",gap:16}}>
          <div style={{fontSize:32}}>⟳</div>
          <div style={{fontSize:15,color:"#808080"}}>Loading data from Google Sheet...</div>
        </div>
      )}
      {status==="error"&&!hasData&&(
        <div style={{display:"flex",alignItems:"center",justifyContent:"center",height:"60vh",flexDirection:"column",gap:16}}>
          <div style={{fontSize:32}}>⚠️</div>
          <div style={{fontSize:15,color:"#dc2626",fontWeight:700}}>Could not load data from Google Sheet</div>
          <div style={{fontSize:13,color:"#808080"}}>Check the browser console for details</div>
          <button onClick={()=>window.location.reload()} style={{background:"#FF5000",color:"#fff",border:"none",borderRadius:8,padding:"10px 20px",cursor:"pointer",fontSize:13,fontWeight:700}}>Try Again</button>
        </div>
      )}
      {hasData&&(
        <div style={{padding:"20px 24px",zoom:fontScale}}>
          {tab==="coaching"&&<CoachingView csms={filteredCSMs} coach={filterCoach} onSelectCSM={selectCSMFn} onSelectCoach={e=>{setFilterCoach(e);setFilterCSM("");}} onClear={()=>{setFilterCoach("");setFilterCSM("");}} skippedCSMs={skippedCSMs.filter(c=>{const i=lk(c.name);if(managerCoaches&&!(i&&managerCoaches.includes(i.c)))return false;if(filterCoach&&(i&&i.c)!==filterCoach)return false;if(filterCSM&&c.name!==filterCSM)return false;return true;})} bobRaw={bobRaw} mcChurn={mcChurn} bcChurn={bcChurn} liveBobDet={liveBobDet} isCsmView={isCsmView} bobAdj={bobAdj} history={history} callData={callData} billingBobByCsm={billingBobByCsm} acctNameToAcct={acctNameToAcct} onTimeByAccount={onTimeByAccount}/>}
          {tab==="digest"&&<DigestView csms={filteredCSMs} filterCoach={filterCoach} filterCSM={filterCSM}
            isCsmView={isCsmView} bobRaw={bobRaw} mcChurn={mcChurn} bcChurn={bcChurn}
            liveBobDet={liveBobDet} callData={callData} qamc={qamc} qass={qass} history={history}
            skippedCSMs={skippedCSMs.filter(c=>{const i=lk(c.name);if(filterCoach&&(i&&i.c)!==filterCoach)return false;if(filterCSM&&c.name!==filterCSM)return false;return true;})}
            bobAdj={bobAdj} getDet={getDet} domoBoq={domoBoq} q3BobCur={q3BobCur} q3Supp={q3Supp} billingBobByCsm={billingBobByCsm}/>}
          {tab==="contests"&&!isCsmView&&<ContestsView/>}
          {tab==="leaderboard"&&<LeaderboardView csms={filteredCSMs} allCsms={csms} bobRaw={bobRaw} history={history} q2DomoBoq={q2DomoBoq} domoBoq={domoBoq} q3BobCur={q3BobCur} q3Supp={q3Supp} rawRev={rawRev} cadenceFull={cadenceFull}/>}
          
          {tab==="revenue"&&<RevenueView rawRev={rawRev} csms={filteredCSMs} filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches} newRevDiag={newRevDiag}/>}
          {tab==="bob"&&<BobView filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches} bobRaw={bobRaw} mcChurn={mcChurn} bcChurn={bcChurn} churnAlerts={churnAlerts} onSelectCSM={selectCSMFn} liveBobDet={liveBobDet} bobAdj={bobAdj} q3BobCur={q3BobCur} domoBoq={domoBoq} q3Supp={q3Supp} q2DomoBoq={q2DomoBoq} bobTab={bobTab} setBobTab={setBobTab} sfBobRows={sfBobLive} acctCoverageByCsm={acctCoverageByCsm} billingDetailRaw={billingDetailRaw} billingBobRows={billingBobRows} billingSummaryRaw={billingSummaryRaw} billingMovementRaw={billingMovementRaw} q3FinalRows={q3FinalRows} keapIdcDiag={keapIdcDiag}/>}
          {tab==="trends"&&<TrendsView history={history} csms={filteredCSMs} filterCoach={filterCoach} filterCSM={filterCSM} callData={callData} qamc={qamc} qass={qass} trendsTab={trendsTab} setTrendsTab={setTrendsTab} callRaw={callRaw} emailToAcct={emailToAcct}/>}
          {tab==="cers"&&<CERView cerAssigned={cerAssigned} filterCoach={filterCoach} filterCSM={filterCSM} csms={filteredCSMs}/>}
          {tab==="calls"&&(
            <div>
              <div style={{display:"flex",gap:2,background:"#ECEEF1",borderRadius:8,padding:3,marginBottom:16,width:"fit-content"}}>
                {[["calls","📞 Calls"],["talktime","🎙️ Talk Time"]].map(([t,l])=>(
                  <button key={t} onClick={()=>setCallsSubTab(t)}
                    style={{padding:"5px 14px",fontSize:12,fontWeight:500,border:"none",borderRadius:6,cursor:"pointer",
                      background:callsSubTab===t?"#fff":"transparent",color:callsSubTab===t?"#29355D":"#808080",
                      boxShadow:callsSubTab===t?"0 1px 3px rgba(0,0,0,.08)":"none"}}>
                    {l}
                  </button>
                ))}
              </div>
              {callsSubTab==="calls" && <TrendsView history={history} csms={filteredCSMs} filterCoach={filterCoach} filterCSM={filterCSM} callData={callData} qamc={qamc} qass={qass} trendsTab="calls" setTrendsTab={()=>{}} hideSubTabs={true} callRaw={callRaw} emailToAcct={emailToAcct}/>}
              {callsSubTab==="talktime" && <TalkTimeView records={talkTimeMapped} filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches}/>}
            </div>
          )}
          {tab==="capacity"&&userSession.role==="master"&&<CapacityView csms={csms} callData={callData} callRaw={callRaw} cadenceFull={cadenceFull} domoBoq={domoBoq} filterCoach={filterCoach} filterCSM={filterCSM}/>}
          {tab==="scc"&&canSeeSCC&&<SCCView rows={sccChurn}/>}
          {tab==="fi"&&<FulfillmentView filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches} rows={fiRows}/>}
          {tab==="cadence"&&<CadenceView filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches} cadenceFull={cadenceFull} acctNameToAcct={acctNameToAcct}/>}
          {tab==="sf_cadence"&&<CadenceSFView filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches}/>}
          {tab==="no_activity"&&<NoActivityView rows={noActivityRows} filterCoach={filterCoach} filterCSM={filterCSM} managerCoaches={managerCoaches}/>}
          {tab==="mydash"&&<MyDashboard csms={filteredCSMs} filterCoach={filterCoach} filterCSM={filterCSM} callData={callData} churnAlerts={churnAlerts} qamc={qamc||[]} qass={qass||[]} domoBoq={domoBoq||[]} q3BobCur={q3BobCur||[]} q3Supp={q3Supp||[]} rawRev={rawRev||[]} cadenceFull={cadenceFull||[]} onNavigate={setTab} onSetTrendsTab={setTrendsTab} onSetBobTab={setBobTab} cerAssigned={cerAssigned} cerCompleted={cerCompleted} fiRows={fiRows} sfBobRows={sfBobSource} callRaw={callRaw} emailToAcct={emailToAcct} acctCoverageByCsm={acctCoverageByCsm} billingBobRows={billingBobRows} billingSummaryRaw={billingSummaryRaw} managerCoaches={managerCoaches} noActivityRows={noActivityRows}/>}
        </div>
      )}

      {/* ── AI COACH PANEL ───────────────────────────────────────────── */}
      {aiOpen&&<div style={{position:"fixed",top:0,right:0,height:"100vh",width:420,background:"#fff",boxShadow:"-4px 0 24px rgba(0,0,0,.12)",zIndex:1000,display:"flex",flexDirection:"column",fontFamily:"Nunito Sans,sans-serif"}}>
        {/* Header */}
        <div style={{background:"#29355D",padding:"16px 20px",display:"flex",alignItems:"center",justifyContent:"space-between",flexShrink:0}}>
          <div>
            <div style={{color:"#fff",fontSize:14,fontWeight:600}}>🤖 AI Coach</div>
            <div style={{color:"rgba(255,255,255,.6)",fontSize:13,marginTop:2}}>
              {filterCSM?"Focused on: "+filterCSM
               :filterCoach?"Focused on: "+COACHES.find(c=>c.e===filterCoach)?.n+"'s team"
               :filterManager?"Focused on: "+MANAGERS.find(m=>m.id===filterManager)?.n+"'s org"
               :"Full team overview"}
            </div>
          </div>
          <button onClick={()=>setAiOpen(false)} style={{background:"rgba(255,255,255,.1)",border:"none",color:"#fff",fontSize:18,lineHeight:1,padding:"4px 10px",borderRadius:6,cursor:"pointer"}}>×</button>
        </div>

        {/* Question picker */}
        {!aiResponse&&!aiLoading&&<div style={{padding:20,flex:1,overflowY:"auto"}}>
          <div style={{fontSize:13,color:"#808080",marginBottom:4,fontWeight:600,textTransform:"uppercase",letterSpacing:".05em"}}>What would you like to explore?</div>
          <div style={{fontSize:13,color:"#808080",marginBottom:14}}>Select a question → Claude opens with your data pre-loaded.</div>
          {[
            ...(filterCSM ? [
              {id:"today",     icon:"🔥", label:"What should I focus on today?", sub:"Priority order across calls, cadence, and FIs"},
              {id:"fi_status", icon:"📋", label:"Where do my Fulfillment Items stand?", sub:"Urgent items and what to tackle first"},
              {id:"goals",     icon:"🎯", label:"How am I tracking for Q3?", sub:"CER progress and retention pace check"},
            ] : []),
            {id:"coaching", icon:"🎯", label:"Coaching priorities",    sub:"Top focus areas and 1:1 talking points"},
            {id:"churn",    icon:"⚠️",  label:"Churn risk analysis",    sub:"At-risk accounts and retention concerns"},
            {id:"revenue",  icon:"💰", label:"Revenue opportunities",  sub:"Upsell, expansion, and growth potential"},
            {id:"custom",   icon:"✏️", label:"Ask your own question",  sub:"Type a specific coaching question"},
          ].map(q=>(
            <div key={q.id}
              onClick={()=>{if(q.id!=="custom")runAI(q.id);else setAiQuestion(q.id);}}
              style={{padding:"14px 16px",borderRadius:10,border:"0.5px solid rgba(41,53,93,.12)",
                background:aiQuestion===q.id?"#F4F6FB":"#fff",marginBottom:8,cursor:"pointer"}}>
              <div style={{display:"flex",alignItems:"center",gap:10}}>
                <span style={{fontSize:20}}>{q.icon}</span>
                <div style={{minWidth:0}}>
                  <div style={{fontSize:13,fontWeight:600,color:"#29355D"}}>{q.label}</div>
                  <div style={{fontSize:13,color:"#808080",marginTop:2}}>{q.sub}</div>
                </div>
              </div>
              {q.id==="custom"&&aiQuestion==="custom"&&(
                <div style={{marginTop:12}} onClick={e=>e.stopPropagation()}>
                  <textarea value={aiCustom} onChange={e=>setAiCustom(e.target.value)}
                    placeholder="e.g. What should I focus on in my next 1:1 with this CSM?"
                    style={{width:"100%",padding:"10px 12px",borderRadius:8,border:"0.5px solid rgba(41,53,93,.2)",
                      fontSize:12,fontFamily:"Nunito Sans,sans-serif",resize:"vertical",minHeight:80,
                      outline:"none",boxSizing:"border-box"}}
                    autoFocus/>
                  <button onClick={()=>runAI("custom")} disabled={!aiCustom.trim()}
                    style={{marginTop:8,width:"100%",padding:"10px",borderRadius:8,border:"none",
                      background:aiCustom.trim()?"#FF5000":"#e5e7eb",color:"#fff",fontSize:13,
                      fontWeight:600,cursor:aiCustom.trim()?"pointer":"not-allowed"}}>
                    Ask →
                  </button>
                </div>
              )}
            </div>
          ))}
        </div>}

        {/* Copied confirmation */}
        {aiResponse==="__copied__"&&<div style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",gap:16,padding:24,textAlign:"center"}}>
          <div style={{fontSize:48}}>📋</div>
          <div style={{fontSize:16,fontWeight:700,color:"#29355D"}}>Prompt copied!</div>
          <div style={{fontSize:12,color:"#808080",lineHeight:1.7,maxWidth:300}}>
            Your coaching prompt and all live dashboard data has been copied to your clipboard.
          </div>
          <div style={{width:"100%",padding:"16px",borderRadius:10,background:"#29355D",fontSize:13,color:"#fff",lineHeight:2,textAlign:"left"}}>
            <div style={{fontWeight:700,marginBottom:4}}>Next steps:</div>
            <div>1. Open <a href="https://claude.ai/new" target="_blank" rel="noreferrer" style={{color:"#FF5000",fontWeight:700}}>claude.ai/new</a></div>
            <div>2. Click the message box</div>
            <div>3. Press <strong>Ctrl+V</strong> (⌘V on Mac) to paste</div>
            <div>4. Press <strong>Enter</strong> to send</div>
          </div>
          <button onClick={()=>{setAiResponse("");setAiQuestion("");setAiCustom("");}}
            style={{width:"100%",padding:"10px",borderRadius:10,border:"0.5px solid rgba(41,53,93,.15)",
              background:"#fff",color:"#29355D",fontSize:12,fontWeight:500,cursor:"pointer"}}>
            ← Ask a different question
          </button>
        </div>}
      </div>}
        {/* Manual copy fallback */}
        {aiResponse==="__manual__"&&<div style={{flex:1,display:"flex",flexDirection:"column",gap:12,padding:20}}>
          <div style={{fontSize:15,fontWeight:700,color:"#29355D"}}>📋 Clipboard unavailable</div>
          <div style={{fontSize:12,color:"#808080"}}>Your browser blocked auto-copy. Select all the text below and copy it manually (Ctrl+A, Ctrl+C).</div>
          <textarea readOnly value={aiCustom||""} onClick={e=>e.target.select()}
            style={{flex:1,minHeight:200,fontSize:13,padding:10,borderRadius:8,border:"1px solid rgba(41,53,93,.15)",resize:"none",fontFamily:"monospace",color:"#29355D"}}/>
          <a href="https://claude.ai/new" target="_blank" rel="noreferrer"
            style={{display:"block",padding:"10px",borderRadius:10,background:"#FF5000",color:"#fff",fontSize:13,fontWeight:600,textAlign:"center",textDecoration:"none"}}>
            Open Claude.ai ↗
          </a>
          <button onClick={()=>{setAiResponse("");setAiQuestion("");}}
            style={{padding:"8px",borderRadius:10,border:"0.5px solid rgba(41,53,93,.15)",background:"#fff",color:"#29355D",fontSize:12,cursor:"pointer"}}>
            ← Back
          </button>
        </div>}
      {aiOpen&&<div onClick={()=>setAiOpen(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,.2)",zIndex:999}}/>}
    </div>
  );
}
