import React, { useState, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  ResponsiveContainer,
  LineChart, Line,
  BarChart, Bar,
  PieChart, Pie, Cell,
  XAxis, YAxis,
  CartesianGrid, Tooltip, Legend
} from 'recharts';
import {
  identifyFileType,
  processTable1,
  processTable2,
  processTable3,
  processTable4,
  processTable5,
  processTable6,
  cleanNA,
  attributeEventToPlan
} from './pipeline';

// Output column layouts
const T1_COLS = ["Order ID","Doctor","Doctor ID","Patient","Patient Name","Patient Email","Patient Type","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Appointment Time","Created At","Company Name","Online Consultation Number","Benefit Type","Status","Source File Name","Source Row Number","Source Group","Data Quality Flag"];
const T2_COLS = ["Order ID","Benefit Type","Expert","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Created At","Appointment Time","Participant","Email","Company Name","Source File Name","Source Row Number","Source Group","Data Quality Flag"];
const T3_COLS = ["ID","Name","Registration ID","Email ID","Gender","DOB","Registration Date","Registered Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Patient Type","Plan Name","Trimester","Caregiver name","City","Company Name","Parent Family Member","Relationship Type","Relationship Member Name","Customer ID","Care Plan Start Date","Care Plan End Date","Enrollment Source","Company","Activation Status","Status","Profile Status","Source File Name","Source Row Number","Source Group","Review Flag","Data Quality Flag"];
const T4_COLS = ["Order ID","Order Date","Patient","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Doctor","Doctor ID","Lab","SKU(s)","Paid Amount","Source File Name","Source Row Number","Source Group","Data Quality Flag"];
const T5_COLS = ["Date","Order ID","SKU","Quantity","Net Price","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Lab","Doctor","Patient Name","Patient ID","Patient Registration","Patient Email","Company","Count","Status","Source File Name","Source Row Number","Source Group","Data Quality Flag"];
const T6_COLS = ["Order Date","Consultation Order","SKU","Quantity","Unit Price","Gross Price","Discount %","Discount Value","Net Price","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Doctor","Patient Name","Patient ID","Patient Registration","Patient Email","Patient Order Count","Payment Mode","Payment Notes","Transaction ID","Status","Company","Source File Name","Source Row Number","Source Group","Data Quality Flag"];

// Check if a value is NA or blank or invalid for graphs/filters
const isNA = (val) => {
  if (val === undefined || val === null) return true;
  const str = String(val).trim().toUpperCase();
  if (str === "" || str === "NA" || str === "N/A" || str === "NAN" || str === "NULL" || str === "NONE" || str === "UNKNOWN" || str === "OTHER") return true;
  if (str === "DONOT USE THIS" || str === "WRISHILA_NEWMI") return true;
  if (/^\(?[xy][0-2]\)?$/i.test(str)) return true;
  if (str === "2 HRS (X1)" || str === "23 (X1)" || str === "2 HRS" || str === "23") return true;
  return false;
};

// Global payload cache dictionary
const payloadCache = {};

const BRAND_COLORS = ["#BC1B23", "#8BB2A0", "#FF7F61", "#FF6875", "#434343", "#FBC2C3", "#EDE1CC"];

const EXCLUDED_COMPANIES = new Set([
  "newmi care demo", "wrishila_newmi", "wrishila newmi", "na", "n/a", "blank", "undefined", "null", "none"
]);

const isExcludedCompany = (co) => {
  if (!co) return true;
  const normalized = String(co).trim().toLowerCase();
  
  if (normalized === "" || EXCLUDED_COMPANIES.has(normalized)) {
    return true;
  }
  
  const specificExclusions = [
    "gmail", "gamil", "gimail", "gimail", "gmial", "gmaili", "gmailll", "googlemail",
    "yahoo", "ryahoo", "hotmail", "outlook", "icloud", "rediffmail", "rediff",
    "rediffgmail", "rediffmailc", "rocketmail", "ymail", "indiamail", "mobileemail",
    "123gmail", "019gmail"
  ];
  if (specificExclusions.includes(normalized)) {
    return true;
  }

  if (normalized.endsWith("gmail")) {
    return true;
  }

  if (/(gmail|gamil|gimal|gimail|gmial|googlemail)/i.test(normalized)) {
    return true;
  }

  if (/(yahoo|ryahoo|ymail)/i.test(normalized)) {
    return true;
  }

  if (/(hotmail|outlook|icloud|rediff|rocketmail)/i.test(normalized)) {
    return true;
  }

  if (/^\d+.*?(mail|domain|g[ia]m[ia]l|yahoo|outlook|hotmail|rediff|icloud|ymail)/i.test(normalized)) {
    return true;
  }

  if (normalized.includes("@") || normalized.includes(".")) {
    return true;
  }

  return false;
};

const CANONICAL_MAP = {
  'abbott': 'Abbott',
  'abhi': 'ABHI',
  'accenture': 'Accenture',
  'accertify': 'Accertify',
  'adityabirla': 'Aditya Birla',
  'adp': 'ADP',
  'airtel': 'Airtel',
  'allstate': 'Allstate',
  'amex': 'Amex',
  'boeing': 'Boeing',
  'brillio': 'Brillio',
  'bt': 'BT',
  'careinsurance': 'Care Insurance',
  'cyient': 'Cyient',
  'dbsi': 'DBSI',
  'deloitte': 'Deloitte',
  'elililly': 'Eli Lilly',
  'epam': 'EPAM',
  'flipkart': 'Flipkart',
  'gtindus': 'GT Indus',
  'heregroup': 'Here Group',
  'hpe': 'HPE',
  'kla': 'KLA',
  'loophealth': 'Loop Health',
  'loreal': 'Loreal',
  'marsh': 'Marsh',
  'marvell': 'Marvell',
  'morningstar': 'Morning Star',
  'newmi': 'Newmi Care',
  'newmicare': 'Newmi Care',
  'pepsico': 'Pepsico',
  'phonepe': 'PhonePe',
  'pinelabs': 'Pine Labs',
  'prudent': 'Prudent',
  'quickheal': 'Quickheal',
  'realpage': 'Real Page',
  'reliance': 'Reliance',
  'sharechat': 'ShareChat',
  'siemens': 'Siemens',
  'smfg': 'SMFG',
  'stryker': 'Stryker',
  'synechron': 'Synechron',
  'target': 'Target',
  'titan': 'Titan',
  'tmdai': 'TMDAI',
  'tmgsl': 'TMGSL',
  'tmlcvbu': 'TML_CVBU',
  'tml_cvbu': 'TML_CVBU',
  'tmlevbu': 'TML_EVBU',
  'tml_evbu': 'TML_EVBU',
  'tmlpvbu': 'TML_PVBU',
  'tml_pvbu': 'TML_PVBU',
  'usl': 'USL',
  'virtusa': 'Virtusa',
  'volvo': 'Volvo',
  'wellsfargo': 'Wells Fargo',
  'westerndigital': 'Western Digital',
  'workday': 'Workday',
  'acme': 'Acme',
  'mrudulacare': 'Mrudula Care'
};

const unmappedCompaniesDebugList = new Set();
const isDevMode = typeof window !== 'undefined' && (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1');

const normalizeCompanyName = (name) => {
  if (!name) return "";
  const s = String(name).trim();
  const normVal = s.toLowerCase().replace(/[\s_\-]+/g, '');
  if (CANONICAL_MAP[normVal]) {
    return CANONICAL_MAP[normVal];
  }
  return s.split(/\s+/).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(" ");
};

const getCleanCompany = (co) => {
  if (!co) return "";
  let val = String(co).trim();
  
  if (isExcludedCompany(val)) return "";

  const hasPlanArtifact = /(femcare|pregcare|pregnancy care|menopause|pmos|pcos|care plan|womencare|womenleads|general health|yoga plan|donot use this)/i.test(val);
  const hasColon = val.includes(':');
  
  if (hasPlanArtifact && hasColon) {
    const parts = val.split(':').map(p => p.trim());
    for (const part of parts) {
      const cleanedPart = getCleanCompany(part);
      if (cleanedPart) return cleanedPart;
    }
    if (isDevMode) unmappedCompaniesDebugList.add(val);
    return "";
  }

  const normVal = val.toLowerCase().replace(/[\s_\-]+/g, '');
  if (CANONICAL_MAP[normVal]) {
    return CANONICAL_MAP[normVal];
  }
  
  const sortedKeys = Object.keys(CANONICAL_MAP).sort((a, b) => b.length - a.length);
  for (const key of sortedKeys) {
    if (val.toLowerCase().indexOf(key) !== -1) {
      return CANONICAL_MAP[key];
    }
  }

  if (hasPlanArtifact || val.length > 25) {
    if (isDevMode) unmappedCompaniesDebugList.add(val);
    return "";
  }

  return normalizeCompanyName(val);
};

// Auto-hide chart helper check
const shouldShowChart = (type, data) => {
  if (!data || data.length === 0) return false;
  if (type === "pie" || type === "donut") {
    const nonZeroCount = data.filter(item => {
      const val = item["Total Sessions"] || item["value"] || item["Revenue"] || 0;
      return val > 0;
    }).length;
    return nonZeroCount >= 2;
  }
  if (type === "line" || type === "monthly") {
    return data.length >= 2;
  }
  if (type === "heatmap") {
    const rows = [...new Set(data.map(r => r["Plan Name"]))].filter(Boolean);
    const cols = [...new Set(data.map(r => r["Service Name"]))].filter(Boolean);
    return rows.length >= 1 && cols.length >= 1;
  }
  return data.length >= 1;
};

function DashboardChartCard({ title, data, type, renderChart, className = "", style = {} }) {
  if (!shouldShowChart(type, data)) {
    return null; // Return null so the browser grid collapses this slot and reflows other charts
  }

  // If it's a bar chart and length is 1, show a compact summary card instead of chart
  if ((type === "bar" || type === "top") && data.length === 1) {
    const item = data[0];
    const keys = Object.keys(item);
    const labelKey = keys.find(k => k.includes("Name") || k.includes("Type") || k.includes("Category") || k.includes("Expert") || k.includes("Doctor") || k.includes("Combination") || k.includes("Clinic")) || keys[0];
    const valKey = keys.find(k => k.includes("Sessions") || k.includes("Users") || k.includes("Count") || k.includes("Revenue") || k.includes("Total") || k.includes("Consultations") || k.includes("Tests")) || keys[1];
    const label = item[labelKey] || "N/A";
    const val = item[valKey] || 0;
    return (
      <div className={`validation-card chart-container ${className}`} style={{ height: '360px', display: 'flex', flexDirection: 'column', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', padding: '1.25rem', boxShadow: 'none', ...style }}>
        <span className="validation-card-title mb-1" style={{ color: '#434343', fontSize: '15px', fontWeight: '700' }}>{title}</span>
        <div style={{ flex: 1, display: 'flex', flexDirection: 'column', justifyContent: 'center', alignItems: 'center', gap: '0.5rem' }}>
          <span style={{ color: '#434343', fontSize: '0.9rem', fontWeight: '500' }}>Single record summary:</span>
          <div style={{ padding: '0.75rem 1.25rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '8px', textAlign: 'center', minWidth: '150px' }}>
            <span style={{ fontSize: '0.85rem', color: 'var(--text-secondary)', display: 'block', textTransform: 'uppercase' }}>{label}</span>
            <span style={{ fontSize: '1.5rem', fontWeight: '700', color: '#BC1B23' }}>{val}</span>
          </div>
        </div>
      </div>
    );
  }

  const chartId = React.useId();
  return (
    <div className={`validation-card chart-container ${className}`} style={{ height: type === 'heatmap' ? 'auto' : '360px', display: 'flex', flexDirection: 'column', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', padding: '1.25rem', boxShadow: 'none', ...style }}>
      <span className="validation-card-title mb-1" style={{ color: '#434343', fontSize: '15px', fontWeight: '700' }}>{title}</span>
      {renderChart(chartId)}
    </div>
  );
}

const enrichProcessedData = (payload) => {
  if (!payload || !payload.sheets) return;
  const { UNIQUE_CUSTOMERS = [], PLAN_INSTANCE_MASTER = [], SERVICE_EVENT_MASTER = [], FINANCIAL_EVENT_MASTER = [] } = payload.sheets;

  // Clean company names in all sheets first
  const cleanSheetCompanies = (sheet, colName) => {
    if (!sheet) return;
    sheet.forEach(row => {
      if (row[colName] !== undefined && row[colName] !== null) {
        row[colName] = getCleanCompany(row[colName]);
      }
    });
  };

  cleanSheetCompanies(UNIQUE_CUSTOMERS, "Company Name");
  cleanSheetCompanies(PLAN_INSTANCE_MASTER, "Company Name");
  cleanSheetCompanies(SERVICE_EVENT_MASTER, "Company Name");
  cleanSheetCompanies(FINANCIAL_EVENT_MASTER, "Company Name");
  cleanSheetCompanies(payload.sheets.MULTIPLE_PLAN_USERS, "Company Name");
  cleanSheetCompanies(payload.sheets.RELATIONSHIP_USERS, "Company Name");

  const patientIdToPlans = new Map();
  const patientIdToCompany = new Map();
  const patientIdToActivatedStatus = new Map();

  PLAN_INSTANCE_MASTER.forEach(p => {
    const pid = p["Patient ID"];
    if (pid) {
      if (!patientIdToPlans.has(pid)) patientIdToPlans.set(pid, []);
      patientIdToPlans.get(pid).push(p);
    }
  });

  UNIQUE_CUSTOMERS.forEach(c => {
    const pid = c["ID"] || c["Customer ID"] || c["Patient ID"];
    if (pid) {
      if (c["Company Name"]) patientIdToCompany.set(pid, c["Company Name"]);
      if (c["Activation Status"]) patientIdToActivatedStatus.set(pid, c["Activation Status"]);
      
      const patPlans = patientIdToPlans.get(pid) || [];
      c._planNames = new Set(patPlans.map(p => p["Plan Name"]).filter(Boolean));
      c._planCategories = new Set(patPlans.map(p => p["Plan Category"]).filter(Boolean));
      c._hasActivatedPlan = patPlans.some(p => p["Plan Name"]);
      c._planStartDates = patPlans.map(p => p["Care Plan Start Date"]).filter(Boolean);
    }
  });

  SERVICE_EVENT_MASTER.forEach(ev => {
    if (ev._enriched) return;
    const pid = ev["Patient ID"];
    const patPlans = patientIdToPlans.get(pid) || [];
    const attributed = attributeEventToPlan(ev, patPlans);
    ev._attributedPlanName = attributed ? attributed["Plan Name"] : "";
    ev._attributedPlanCat = attributed ? attributed["Plan Category"] : "";
    ev._enriched = true;
  });

  FINANCIAL_EVENT_MASTER.forEach(f => {
    if (f._enriched) return;
    const pid = f["Patient ID"];
    const patPlans = patientIdToPlans.get(pid) || [];
    const attributed = patPlans.find(p => p["Plan Name"] === f["Service Name"]);
    f._attributedPlanName = attributed ? attributed["Plan Name"] : "";
    f._attributedPlanCat = attributed ? attributed["Plan Category"] : "";
    f._enriched = true;
  });
};

const buildKpiCard = (label, val, color, isCore, key) => {
  if (val === undefined || val === null || val === "") return null;
  if (typeof val === "number" && isNaN(val)) return null;
  const str = String(val).trim().toUpperCase();
  if (str === "NAN" || str === "NA" || str === "N/A" || str === "UNDEFINED" || str === "NULL") return null;

  if (!isCore) {
    if (val === 0 || val === "0" || val === "0.0" || val === "0.00" || val === "₹0" || val === "₹0.00" || val === "0%") {
      return null;
    }
  }

  const valStr = String(val).trim();
  let valFontSize = '1.85rem';
  if (valStr.length > 25) {
    valFontSize = '1.05rem';
  } else if (valStr.length > 18) {
    valFontSize = '1.25rem';
  } else if (valStr.length > 12) {
    valFontSize = '1.5rem';
  }

  return (
    <div key={key} className="validation-card kpi-card-interactive" style={{ 
      padding: '1.25rem 1.5rem', 
      display: 'flex', 
      flexDirection: 'column', 
      justifyContent: 'space-between', 
      minHeight: '100px', 
      borderLeft: `4px solid ${color}`, 
      background: '#FFFDFA', 
      borderTop: '1px solid #EDE1CC', 
      borderRight: '1px solid #EDE1CC', 
      borderBottom: '1px solid #EDE1CC', 
      borderRadius: '8px', 
      boxShadow: '0 4px 6px -1px rgba(67, 67, 67, 0.05), 0 2px 4px -1px rgba(67, 67, 67, 0.03)',
      wordBreak: 'break-word',
      overflowWrap: 'anywhere'
    }}>
      <span style={{ 
        fontSize: '0.75rem', 
        fontWeight: '700', 
        textTransform: 'uppercase', 
        color: 'rgba(67, 67, 67, 0.6)', 
        letterSpacing: '0.5px',
        lineHeight: '1.2',
        wordBreak: 'break-word'
      }}>{label}</span>
      <span style={{ 
        fontSize: valFontSize, 
        fontWeight: '800', 
        color: color, 
        marginTop: '0.5rem',
        lineHeight: '1.1',
        wordBreak: 'break-word'
      }}>{val}</span>
    </div>
  );
};

const checkKpiValidity = (kpi) => {
  if (!kpi) return null;
  const val = kpi.val;
  if (val === undefined || val === null || val === "") return null;
  if (typeof val === "number" && isNaN(val)) return null;
  const str = String(val).trim().toUpperCase();
  if (str === "NAN" || str === "NA" || str === "N/A" || str === "UNDEFINED" || str === "NULL") return null;

  if (!kpi.isCore) {
    if (val === 0 || val === "0" || val === "0.0" || val === "0.00" || val === "₹0" || val === "₹0.00" || val === "0%") {
      return null;
    }
  }
  return kpi;
};

const hasAnyCharts = (tab, data) => {
  if (!data) return false;
  if (tab === "EXECUTIVE_DASHBOARD") {
    return (
      shouldShowChart("bar", data.chartTopServices) ||
      shouldShowChart("bar", data.chartTopPlans) ||
      shouldShowChart("bar", data.chartTopCompanies) ||
      shouldShowChart("bar", data.chartCocoClinics) ||
      shouldShowChart("bar", data.chartDocoClinics) ||
      shouldShowChart("bar", data.chartTopLabTests) ||
      shouldShowChart("bar", data.chartTopGroupSessions) ||
      shouldShowChart("bar", data.chartTopDocConsults) ||
      shouldShowChart("bar", data.chartTopDocLabs) ||
      shouldShowChart("line", data.chartMonthly) ||
      shouldShowChart("line", data.chartRevenueMonthly) ||
      shouldShowChart("pie", data.chartRevenueCategory) ||
      shouldShowChart("pie", data.chartClinicTypeSplit) ||
      shouldShowChart("pie", data.chartPatientTypeSplit)
    );
  }
  if (tab === "COMPANY_DASHBOARD") {
    return (
      shouldShowChart("line", data.chartMonthly) ||
      shouldShowChart("bar", data.chartTopServices) ||
      shouldShowChart("bar", data.chartPlanWiseSessions) ||
      shouldShowChart("pie", data.chartCategorySplit) ||
      shouldShowChart("bar", data.chartFunnel) ||
      shouldShowChart("bar", data.chartMultiPlan) ||
      shouldShowChart("heatmap", data.chartHeatmap) ||
      shouldShowChart("bar", data.chartRel) ||
      shouldShowChart("line", data.chartRevenueMonthly) ||
      shouldShowChart("pie", data.chartClinicTypeSplit) ||
      shouldShowChart("bar", data.chartDocUtilization) ||
      shouldShowChart("pie", data.chartPatientTypeSplit)
    );
  }
  if (tab === "DOCTOR_DASHBOARD") {
    return (
      shouldShowChart("line", data.docMonthlyTrend) ||
      shouldShowChart("pie", data.docServiceSplit) ||
      shouldShowChart("pie", data.docPatientTypeSplit) ||
      shouldShowChart("bar", data.docLabTestUtilization) ||
      shouldShowChart("bar", data.chartTopDocConsults) ||
      shouldShowChart("bar", data.chartTopDocLabs) ||
      shouldShowChart("line", data.docRevenueTrend) ||
      shouldShowChart("pie", data.chartOnlineOffline)
    );
  }
  return false;
};

const getChartDefs = (chartId) => {
  const normId = String(chartId || "").replace(/:/g, "_");
  return {
    normId,
    gradRed: `gradRed_${normId}`,
    gradSage: `gradSage_${normId}`,
    gradCoral: `gradCoral_${normId}`,
    gradPink: `gradPink_${normId}`,
    gradGray: `gradGray_${normId}`,
    shadowId: `shadow_${normId}`
  };
};

const renderGradients = (chartId) => {
  const { gradRed, gradSage, gradCoral, gradPink, gradGray, shadowId } = getChartDefs(chartId);
  return (
    <>
      <filter id={shadowId} x="-10%" y="-10%" width="120%" height="120%">
        <feDropShadow dx="0" dy="4" stdDeviation="4" floodColor="#434343" floodOpacity="0.12" />
      </filter>
      <linearGradient id={gradRed} x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stopColor="#BC1B23" stopOpacity={0.95} />
        <stop offset="100%" stopColor="#FF6875" stopOpacity={0.7} />
      </linearGradient>
      <linearGradient id={gradSage} x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stopColor="#8BB2A0" stopOpacity={0.95} />
        <stop offset="100%" stopColor="#EDE1CC" stopOpacity={0.7} />
      </linearGradient>
      <linearGradient id={gradCoral} x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stopColor="#FF7F61" stopOpacity={0.95} />
        <stop offset="100%" stopColor="#EDE1CC" stopOpacity={0.7} />
      </linearGradient>
      <linearGradient id={gradPink} x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stopColor="#FF6875" stopOpacity={0.95} />
        <stop offset="100%" stopColor="#FBC2C3" stopOpacity={0.7} />
      </linearGradient>
      <linearGradient id={gradGray} x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stopColor="#434343" stopOpacity={0.95} />
        <stop offset="100%" stopColor="#EDE1CC" stopOpacity={0.7} />
      </linearGradient>
    </>
  );
};

export default function App() {
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isRefreshing, setIsRefreshing] = useState(false);
  const [isDashboardLoading, setIsDashboardLoading] = useState(false);
  const [progressPercent, setProgressPercent] = useState(0);
  const [progressPhase, setProgressPhase] = useState("");
  
  // Dashboard selections
  const [processedData, setProcessedData] = useState(null);
  const [viewMode, setViewMode] = useState("UPLOAD");
  const [activeDashboardTab, setActiveDashboardTab] = useState("EXECUTIVE_DASHBOARD");
  const [selectedCompany, setSelectedCompany] = useState("All Companies");
  const [selectedClinic, setSelectedClinic] = useState("All Clinics");
  const [selectedDoctor, setSelectedDoctor] = useState("All Doctors");
  const [selectedMonth, setSelectedMonth] = useState("All Months");
  const [selectedYear, setSelectedYear] = useState("All Years");
  const [selectedPlan, setSelectedPlan] = useState("All Plans");
  const [selectedPlanCategory, setSelectedPlanCategory] = useState("All Categories");
  const [selectedServiceCategory, setSelectedServiceCategory] = useState("All Categories");
  const [selectedService, setSelectedService] = useState("All Services");
  const [selectedClinicType, setSelectedClinicType] = useState("All Types");
  const [selectedPatientType, setSelectedPatientType] = useState("All Types");
  const [selectedOnlineOffline, setSelectedOnlineOffline] = useState("All");
  const [asOfDate, setAsOfDate] = useState(() => new Date().toISOString().split('T')[0]);
  
  // UI Tabs & Console logs
  const [logs, setLogs] = useState([]);
  const [errorMsg, setErrorMsg] = useState("");
  const [dragging, setDragging] = useState(false);
  const [showExecMore, setShowExecMore] = useState(false);
  
  // Duplicate Upload Handling
  const [showDuplicateModal, setShowDuplicateModal] = useState(false);
  const [pendingDuplicateFiles, setPendingDuplicateFiles] = useState([]);
  
  const fileInputRef = useRef(null);
  const workerRef = useRef(null);

  // Diagnostic log streamer
  const addLog = (message, type = "info") => {
    const timestamp = new Date().toLocaleTimeString();
    setLogs(prev => [...prev, { timestamp, message, type }]);
  };

  // Reset workspace
  const handleResetWorkspace = () => {
    setUploadedFiles([]);
    setProcessedData(null);
    setSelectedCompany("All Companies");
    setSelectedClinic("All Clinics");
    setSelectedDoctor("All Doctors");
    setSelectedMonth("All Months");
    setSelectedYear("All Years");
    setSelectedPlan("All Plans");
    setSelectedPlanCategory("All Categories");
    setSelectedServiceCategory("All Categories");
    setSelectedService("All Services");
    setSelectedClinicType("All Types");
    setSelectedPatientType("All Types");
    setSelectedOnlineOffline("All");
    setErrorMsg("");
    setLogs([]);
    setProgressPercent(0);
    setProgressPhase("");
    setViewMode("UPLOAD");
    addLog("Workspace successfully reset. Ready for new Excel files.", "info");
    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  // Drag and drop events
  const handleDragOver = (e) => {
    e.preventDefault();
    setDragging(true);
  };
  const handleDragLeave = () => {
    setDragging(false);
  };
  const handleDrop = async (e) => {
    e.preventDefault();
    setDragging(false);
    setErrorMsg("");
    const files = Array.from(e.dataTransfer.files);
    await handleFileSelection(files);
  };
  const triggerFileInput = () => {
    fileInputRef.current.click();
  };
  const handleFileChange = async (e) => {
    setErrorMsg("");
    const files = Array.from(e.target.files);
    await handleFileSelection(files);
    e.target.value = "";
  };

  // Parsing using SheetJS
  const parseExcelFile = (file) => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          // Parse only sheet names first to get the first worksheet name quickly
          const sheetNamesBook = XLSX.read(data, { type: 'array', bookSheets: true });
          const firstSheetName = sheetNamesBook.SheetNames[0];
          
          // Now read ONLY the first sheet, skipping styles, formulas, and HTML
          const workbook = XLSX.read(data, { 
            type: 'array', 
            sheets: [firstSheetName],
            cellFormula: false,
            cellHTML: false,
            cellStyles: false
          });
          
          const worksheet = workbook.Sheets[firstSheetName];
          const rows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
          
          const headers = [];
          if (worksheet['!ref']) {
            const sheetRange = XLSX.utils.decode_range(worksheet['!ref']);
            for (let C = sheetRange.s.c; C <= sheetRange.e.c; ++C) {
              const cell = worksheet[XLSX.utils.encode_cell({ r: sheetRange.s.r, c: C })];
              if (cell && cell.v !== undefined) {
                headers.push(String(cell.v).trim());
              }
            }
          }
          resolve({ headers, rows });
        } catch (err) {
          reject(err);
        }
      };
      reader.onerror = (err) => reject(err);
      reader.readAsArrayBuffer(file);
    });
  };

  const handleFileSelection = async (files) => {
    addLog(`Ingesting ${files.length} file(s) into workspace...`, "info");
    
    const xlsxFiles = files.filter(f => 
      f.name.endsWith('.xlsx') || f.name.endsWith('.xls') || f.name.endsWith('.xlsm')
    );
    
    if (xlsxFiles.length === 0) {
      setErrorMsg("Please upload Excel files only (.xlsx, .xls, .xlsm)");
      addLog("Failed: Non-Excel files uploaded", "danger");
      return;
    }
    
    // Check duplicates by filename + size + last modified date
    const duplicates = [];
    const clearFiles = [];
    
    xlsxFiles.forEach(file => {
      const isDup = uploadedFiles.some(f => 
        f.name === file.name && f.rawSize === file.size && f.lastModified === file.lastModified
      );
      if (isDup) {
        duplicates.push(file);
      } else {
        clearFiles.push(file);
      }
    });
    
    if (duplicates.length > 0) {
      setPendingDuplicateFiles(duplicates);
      setShowDuplicateModal(true);
      if (clearFiles.length > 0) {
        await processFilesList(clearFiles);
      }
    } else {
      await processFilesList(clearFiles);
    }
  };

  const processFilesList = async (files) => {
    const newFiles = [...uploadedFiles];
    
    for (const file of files) {
      try {
        addLog(`Parsing structural columns for: ${file.name}...`, "info");
        const { headers, rows } = await parseExcelFile(file);
        const fileType = identifyFileType(headers);
        
        // Remove existing if overwriting
        const idx = newFiles.findIndex(f => f.name === file.name);
        if (idx !== -1) newFiles.splice(idx, 1);
        
        newFiles.push({
          name: file.name,
          rawSize: file.size,
          lastModified: file.lastModified,
          size: (file.size / 1024).toFixed(1) + " KB",
          headers,
          rows,
          detectedType: fileType
        });
        
        if (fileType !== "UNKNOWN") {
          addLog(`✓ Matched: ${file.name} as ${fileType}`, "success");
        } else {
          addLog(`⚠ Unrecognized column structure in file: ${file.name}`, "warning");
        }
      } catch (err) {
        addLog(`✗ Error parsing ${file.name}: ${err.message}`, "danger");
      }
    }
    setUploadedFiles(newFiles);
    setProcessedData(null);
  };

  const handleOverwriteDuplicate = async () => {
    setShowDuplicateModal(false);
    await processFilesList(pendingDuplicateFiles);
    setPendingDuplicateFiles([]);
  };

  const handleSkipDuplicate = () => {
    setShowDuplicateModal(false);
    setPendingDuplicateFiles([]);
    addLog("Duplicate file ingestion skipped by user.", "warning");
  };

  const deleteFile = (index) => {
    const filename = uploadedFiles[index].name;
    setUploadedFiles(prev => prev.filter((_, i) => i !== index));
    setProcessedData(null);
    addLog(`Removed file ${filename} from workspace`, "warning");
  };

  // Check required groups
  const checkRequiredSourceGroups = () => {
    const groups = new Set(uploadedFiles.map(f => f.detectedType));
    const hasPatient = groups.has("PATIENT_PROFILE_PLAN");
    const hasService = groups.has("ONLINE_CONSULTATION") || 
                       groups.has("GROUP_SESSION") || 
                       groups.has("EXISTING_LAB_DATA") || 
                       groups.has("NEW_LAB_REPORT") || 
                       groups.has("OFFLINE_VISIT");
    return { hasPatient, hasService };
  };

  const handleProcessData = () => {
    setIsProcessing(true);
    setErrorMsg("");
    setLogs([]);
    setProgressPercent(0);
    setProgressPhase("Initializing Pipeline Web Worker...");
    addLog("=== Launching Cleaning & Master Pipeline Worker ===", "success");

    // Cache lookup key
    const cacheKey = JSON.stringify(uploadedFiles.map(f => `${f.name}-${f.rawSize}-${f.lastModified}`)) + `-${asOfDate}`;
    if (payloadCache[cacheKey]) {
      addLog("✓ Dashboard payload fetched from memory cache!", "success");
      enrichProcessedData(payloadCache[cacheKey]);
      setProcessedData(payloadCache[cacheKey]);
      setViewMode("DASHBOARD");
      setIsProcessing(false);
      return;
    }

    try {
      workerRef.current = new Worker(new URL('./worker.js', import.meta.url), { type: 'module' });
      
      workerRef.current.onmessage = (e) => {
        const { type, phase, percent, buffer, cleanedBuffer, validationStats, sheetsData, message, masterBlocked, missingRequiredGroups, blockingMessages } = e.data;
        
        if (type === 'progress') {
          requestAnimationFrame(() => {
            setProgressPhase(phase);
            setProgressPercent(percent);
            addLog(`[Worker] ${phase} (${percent}%)`, "info");
          });
        } else if (type === 'completed') {
          addLog("✓ In-browser Web Worker pipeline finished successfully!", "success");
          
          const resultPayload = {
            buffer: buffer,
            cleanedBuffer: cleanedBuffer,
            validation: validationStats,
            sheets: sheetsData,
            masterBlocked: masterBlocked,
            missingRequiredGroups: missingRequiredGroups,
            blockingMessages: blockingMessages
          };
          enrichProcessedData(resultPayload);
          payloadCache[cacheKey] = resultPayload;
          
          setProcessedData(resultPayload);
          setViewMode("DASHBOARD");
          setIsProcessing(false);
          
          if (masterBlocked && blockingMessages && blockingMessages.length > 0) {
            setErrorMsg(blockingMessages.join("\n"));
          }
        } else if (type === 'error') {
          addLog(`✗ Worker error: ${message}`, "danger");
          setErrorMsg(`Ingestion Error: ${message}`);
          setIsProcessing(false);
        }
      };

      workerRef.current.postMessage({
        files: uploadedFiles,
        asOfDate: asOfDate
      });
      
    } catch (err) {
      setErrorMsg(`Failed to launch Web Worker: ${err.message}`);
      addLog(`Failed to launch Web Worker: ${err.message}`, "danger");
      setIsProcessing(false);
    }
  };

  const handleDownloadMasterPipeline = () => {
    if (!processedData || !processedData.buffer) return;
    addLog("Downloading master workbook...", "info");
    
    const blob = new Blob([processedData.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'Newmi_Master_Pipeline_Output.xlsx';
    link.click();
    URL.revokeObjectURL(url);
    addLog("✓ Workbook downloaded successfully!", "success");
  };

  const handleDownloadCleanedOutput = () => {
    if (!processedData || !processedData.cleanedBuffer) return;
    addLog("Downloading cleaned workbook...", "info");
    
    const blob = new Blob([processedData.cleanedBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'Cleaned_Output.xlsx';
    link.click();
    URL.revokeObjectURL(url);
    addLog("✓ Cleaned workbook downloaded successfully!", "success");
  };

  useEffect(() => {
    return () => {
      if (workerRef.current) {
        workerRef.current.terminate();
      }
    };
  }, []);

  const triggerLoaderAnimation = (callback) => {
    setIsDashboardLoading(true);
    setTimeout(() => {
      callback();
    }, 50);
  };

  // List filter options
  // Date range finder helper
  const getDataPeriod = (events, plans, finEvents) => {
    let minTime = Infinity;
    let maxTime = -Infinity;

    const parseAndCompare = (val) => {
      if (!val) return;
      const str = String(val).trim().toUpperCase();
      if (str === "" || str === "NA" || str === "N/A" || str === "NAN" || str === "NULL" || str === "NONE" || str === "UNKNOWN" || str === "OTHER" || str === "BLANK" || str === "UNDEFINED") return;

      let t = null;
      if (/^\d{4}-\d{2}$/.test(str)) {
        t = Date.parse(str + "-01");
      } else {
        t = Date.parse(val);
      }
      if (t && !isNaN(t)) {
        const year = new Date(t).getFullYear();
        if (year > 2000 && year < 2100) {
          if (t < minTime) minTime = t;
          if (t > maxTime) maxTime = t;
        }
      }
    };

    const keysToCheck = ["Service Date", "Month Key", "Order Date", "Date", "Appointment Time", "Created At", "Care Plan Start Date", "Care Plan End Date", "Registration Date"];

    events.forEach(ev => {
      keysToCheck.forEach(k => parseAndCompare(ev[k]));
    });
    plans.forEach(pl => {
      keysToCheck.forEach(k => parseAndCompare(pl[k]));
    });
    finEvents.forEach(f => {
      keysToCheck.forEach(k => parseAndCompare(f[k]));
    });

    if (minTime === Infinity || maxTime === -Infinity) {
      return "Not available";
    }

    const dMin = new Date(minTime);
    const dMax = new Date(maxTime);

    const formatMonthYear = (d) => {
      return d.toLocaleString('default', { month: 'long', year: 'numeric' });
    };

    return `${formatMonthYear(dMin)} to ${formatMonthYear(dMax)}`;
  };

  const getFilterLists = () => {
    if (!processedData) return {
      companies: [], clinics: [], doctors: [], months: [], years: [],
      plans: [], planCategories: [], serviceCategories: [], services: [],
      clinicTypes: ["COCO", "DOCO", "B2B/Online"], patientTypes: []
    };
    const { UNIQUE_CUSTOMERS, SERVICE_EVENT_MASTER, PLAN_INSTANCE_MASTER, COMPANY_LIST = [] } = processedData.sheets;
    
    const companies = COMPANY_LIST.map(c => c["Company Name"]).filter(Boolean);
      
    const clinics = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Clinic"]).filter(Boolean))]
      .filter(c => !isNA(c) && c.toLowerCase() !== "demo account")
      .sort();
      
    const doctors = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Doctor / Expert"]).filter(Boolean))]
      .filter(d => !isNA(d) && d.toLowerCase() !== "dr demo")
      .sort();

    const months = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Service Month"]).filter(Boolean))].sort((a, b) => {
      const monthsOrder = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
      return monthsOrder.indexOf(a) - monthsOrder.indexOf(b);
    });
    
    const years = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Service Year"]).filter(Boolean))].sort();
    const plans = [...new Set(PLAN_INSTANCE_MASTER.map(p => p["Plan Name"]).filter(Boolean))].filter(p => !isNA(p)).sort();
    const planCategories = [...new Set(PLAN_INSTANCE_MASTER.map(p => p["Plan Category"]).filter(Boolean))].filter(c => !isNA(c)).sort();
    const serviceCategories = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Service Category"]).filter(Boolean))].filter(c => !isNA(c)).sort();
    const services = [...new Set(SERVICE_EVENT_MASTER.map(e => e["Service Name"]).filter(Boolean))].filter(s => !isNA(s)).sort();
    const patientTypes = [...new Set(UNIQUE_CUSTOMERS.map(c => c["Patient Type"]).filter(Boolean))].filter(t => !isNA(t)).sort();
    
    return {
      companies, clinics, doctors, months, years, plans,
      planCategories, serviceCategories, services,
      clinicTypes: ["COCO", "DOCO", "B2B/Online"], patientTypes
    };
  };

  const filters = React.useMemo(() => {
    return getFilterLists();
  }, [processedData]);

  const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

  const parseYmdString = (ymdStr) => {
    if (!ymdStr) return { month: "", year: "" };
    const parts = String(ymdStr).split("-");
    if (parts.length === 3) {
      const year = parts[0];
      const mNum = parseInt(parts[1], 10);
      if (mNum >= 1 && mNum <= 12) {
        return { month: MONTH_NAMES[mNum - 1], year: year };
      }
    }
    return { month: "", year: "" };
  };

  const FILTERS_BY_DASHBOARD = {
    executive: [
      "selectedDoctor",
      "selectedServiceCategory",
      "selectedClinicType",
      "selectedClinic",
      "selectedMonth",
      "selectedYear",
      "selectedCompany",
      "selectedPlan",
      "selectedPlanCategory"
    ],
    company: [
      "selectedServiceCategory",
      "selectedPlan",
      "selectedMonth",
      "selectedYear",
      "selectedCompany"
    ],
    doctor: [
      "selectedMonth",
      "selectedYear",
      "selectedDoctor",
      "selectedClinicType"
    ]
  };

  const getActiveFilters = (activeTab, globalFilters) => {
    const mapping = {
      "EXECUTIVE_DASHBOARD": "executive",
      "COMPANY_DASHBOARD": "company",
      "DOCTOR_DASHBOARD": "doctor"
    };
    const key = mapping[activeTab] || "executive";
    const allowedKeys = FILTERS_BY_DASHBOARD[key] || [];

    const defaults = {
      selectedCompany: "All Companies",
      selectedClinic: "All Clinics",
      selectedDoctor: "All Doctors",
      selectedMonth: "All Months",
      selectedYear: "All Years",
      selectedPlan: "All Plans",
      selectedPlanCategory: "All Categories",
      selectedServiceCategory: "All Categories",
      selectedService: "All Services",
      selectedClinicType: "All Types",
      selectedPatientType: "All Types",
      selectedOnlineOffline: "All"
    };

    const activeFilters = {};
    Object.keys(defaults).forEach(k => {
      activeFilters[k] = allowedKeys.includes(k) ? globalFilters[k] : defaults[k];
    });

    return activeFilters;
  };

  const isDateOnOrBefore = (rowMonth, rowYear, selectedMonth, selectedYear) => {
    if (selectedYear === "All Years") return true;
    if (!rowYear || isNaN(parseInt(rowYear, 10))) return false;

    if (selectedMonth === "All Months") {
      return Number(rowYear) <= Number(selectedYear);
    }

    if (!rowMonth) return false;
    const rowMonthIdx = MONTH_NAMES.indexOf(rowMonth);
    const selMonthIdx = MONTH_NAMES.indexOf(selectedMonth);
    if (rowMonthIdx === -1 || selMonthIdx === -1) return false;

    return Number(rowYear) * 12 + rowMonthIdx <= Number(selectedYear) * 12 + selMonthIdx;
  };

  const matchesExactMonthYear = (rowMonth, rowYear, selectedMonth, selectedYear) => {
    if (selectedYear === "All Years") return true;
    if (!rowYear || isNaN(parseInt(rowYear, 10))) return false;

    if (selectedMonth === "All Months") {
      return String(rowYear) === String(selectedYear);
    }

    if (!rowMonth) return false;
    return String(rowYear) === String(selectedYear) && rowMonth === selectedMonth;
  };

  const matchesEvent = (ev, activeTab, targetFilters) => {
    if (!ev) return false;
    if (ev["Company Name"] && isExcludedCompany(ev["Company Name"])) return false;
    if (ev["Clinic"] === "Demo Account" || ev["Doctor / Expert"] === "Dr Demo") return false;

    // Company filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedCompany !== "All Companies" && ev["Company Name"] !== targetFilters.selectedCompany) return false;
    }

    // Date filtering (exact)
    if (!matchesExactMonthYear(ev["Service Month"], ev["Service Year"], targetFilters.selectedMonth, targetFilters.selectedYear)) return false;

    // Doctor filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "DOCTOR_DASHBOARD") {
      if (targetFilters.selectedDoctor !== "All Doctors" && ev["Doctor / Expert"] !== targetFilters.selectedDoctor) return false;
    }

    // Service Category filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedServiceCategory !== "All Categories" && ev["Service Category"] !== targetFilters.selectedServiceCategory) return false;
    }

    // Clinic Type filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "DOCTOR_DASHBOARD") {
      if (targetFilters.selectedClinicType !== "All Types" && ev["Clinic Type (DOCO/COCO/Online)"] !== targetFilters.selectedClinicType) return false;
    }

    // Clinic filtering
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      if (targetFilters.selectedClinic !== "All Clinics" && ev["Clinic"] !== targetFilters.selectedClinic) return false;
    }

    // Plan filtering
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      const pName = ev._attributedPlanName || "";
      const pCat = ev._attributedPlanCat || "";
      if (targetFilters.selectedPlan !== "All Plans" && pName !== targetFilters.selectedPlan) return false;
      if (targetFilters.selectedPlanCategory !== "All Categories" && pCat !== targetFilters.selectedPlanCategory) return false;
    }
    if (activeTab === "COMPANY_DASHBOARD") {
      const pName = ev._attributedPlanName || "";
      if (targetFilters.selectedPlan !== "All Plans" && pName !== targetFilters.selectedPlan) return false;
    }

    return true;
  };

  const matchesCustomer = (c, activeTab, targetFilters) => {
    if (!c) return false;
    if (c["Company Name"] && isExcludedCompany(c["Company Name"])) return false;
    if (c["Registered Clinic"] === "Demo Account") return false;

    // Company filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedCompany !== "All Companies" && c["Company Name"] !== targetFilters.selectedCompany) return false;
    }

    // Date filtering (cumulative)
    const regDate = c["Registration Date"];
    const { month: regMonth, year: regYear } = parseYmdString(regDate);
    if (!isDateOnOrBefore(regMonth, regYear, targetFilters.selectedMonth, targetFilters.selectedYear)) return false;

    // Executive tab specific
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      if (targetFilters.selectedClinicType !== "All Types" && c["Clinic Type (DOCO/COCO/Online)"] !== targetFilters.selectedClinicType) return false;
      
      if (targetFilters.selectedPlan !== "All Plans") {
        if (!c._planNames || !c._planNames.has(targetFilters.selectedPlan)) return false;
      }
      if (targetFilters.selectedPlanCategory !== "All Categories") {
        if (!c._planCategories || !c._planCategories.has(targetFilters.selectedPlanCategory)) return false;
      }
    }

    // Company tab specific
    if (activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedPlan !== "All Plans") {
        if (!c._planNames || !c._planNames.has(targetFilters.selectedPlan)) return false;
      }
    }

    return true;
  };

  const matchesPlan = (p, activeTab, targetFilters) => {
    if (!p) return false;
    if (p["Company Name"] && isExcludedCompany(p["Company Name"])) return false;
    if (p["Plan Name"] === "Donot use this") return false;

    // Company filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedCompany !== "All Companies" && p["Company Name"] !== targetFilters.selectedCompany) return false;
    }

    // Date filtering (cumulative)
    const startDate = p["Care Plan Start Date"];
    const { month: startMonth, year: startYear } = parseYmdString(startDate);
    if (!isDateOnOrBefore(startMonth, startYear, targetFilters.selectedMonth, targetFilters.selectedYear)) return false;

    // Plan filtering
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      if (targetFilters.selectedPlan !== "All Plans" && p["Plan Name"] !== targetFilters.selectedPlan) return false;
      if (targetFilters.selectedPlanCategory !== "All Categories" && p["Plan Category"] !== targetFilters.selectedPlanCategory) return false;
    }

    if (activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedPlan !== "All Plans" && p["Plan Name"] !== targetFilters.selectedPlan) return false;
    }

    return true;
  };

  const matchesFin = (f, activeTab, targetFilters) => {
    if (!f) return false;
    if (f["Company Name"] && isExcludedCompany(f["Company Name"])) return false;
    if (f["Clinic"] === "Demo Account" || f["Doctor / Expert"] === "Dr Demo") return false;

    // Company filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedCompany !== "All Companies" && f["Company Name"] !== targetFilters.selectedCompany) return false;
    }

    // Date filtering (exact)
    const svcDate = f["Service Date"];
    const { month: svcMonth, year: svcYear } = parseYmdString(svcDate);
    if (!matchesExactMonthYear(svcMonth, svcYear, targetFilters.selectedMonth, targetFilters.selectedYear)) return false;

    // Doctor filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "DOCTOR_DASHBOARD") {
      if (targetFilters.selectedDoctor !== "All Doctors" && f["Doctor / Expert"] !== targetFilters.selectedDoctor) return false;
    }

    // Service Category filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "COMPANY_DASHBOARD") {
      if (targetFilters.selectedServiceCategory !== "All Categories" && f["Service Category"] !== targetFilters.selectedServiceCategory) return false;
    }

    // Clinic Type filtering
    if (activeTab === "EXECUTIVE_DASHBOARD" || activeTab === "DOCTOR_DASHBOARD") {
      if (targetFilters.selectedClinicType !== "All Types" && f["Clinic Type (DOCO/COCO/Online)"] !== targetFilters.selectedClinicType) return false;
    }

    // Clinic filtering
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      if (targetFilters.selectedClinic !== "All Clinics" && f["Clinic"] !== targetFilters.selectedClinic) return false;
    }

    // Plan filtering
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      const pName = f._attributedPlanName || "";
      const pCat = f._attributedPlanCat || "";
      if (targetFilters.selectedPlan !== "All Plans" && pName !== targetFilters.selectedPlan) return false;
      if (targetFilters.selectedPlanCategory !== "All Categories" && pCat !== targetFilters.selectedPlanCategory) return false;
    }
    if (activeTab === "COMPANY_DASHBOARD") {
      const pName = f._attributedPlanName || "";
      if (targetFilters.selectedPlan !== "All Plans" && pName !== targetFilters.selectedPlan) return false;
    }

    return true;
  };

  const computeDashboardMetrics = (filteredEvents, filteredCustomers, filteredPlans, filteredFinEvents, filteredMulti, filteredRel, activeTab, targetFilters) => {
    const {
      selectedCompany,
      selectedClinic,
      selectedDoctor,
      selectedMonth,
      selectedYear,
      selectedPlan,
      selectedPlanCategory,
      selectedServiceCategory,
      selectedService,
      selectedClinicType,
      selectedPatientType,
      selectedOnlineOffline
    } = targetFilters;

    const eligibleCount = filteredCustomers.length;

    // Set intersection for Engaged Members (Safeguard 7)
    const activatedPatientIds = new Set(
      filteredPlans
        .filter(p => p["Patient ID"] && p["Plan Name"] && String(p["Plan Name"]).trim() !== "")
        .map(p => p["Patient ID"])
    );
    const uniqueUsersActivated = activatedPatientIds.size;

    const serviceUserIds = new Set(
      filteredEvents
        .filter(e => e["Patient ID"])
        .map(e => e["Patient ID"])
    );

    let engagedCount = 0;
    activatedPatientIds.forEach(id => {
      if (serviceUserIds.has(id)) {
        engagedCount++;
      }
    });

    const engagedMembers = Math.min(engagedCount, uniqueUsersActivated);
    const unengagedMembers = Math.max(0, uniqueUsersActivated - engagedMembers);
    const engagementRate = uniqueUsersActivated > 0 ? (engagedMembers / uniqueUsersActivated) : 0;

    const totalSessions = filteredEvents.length;
    const avgSessions = engagedMembers > 0 ? (totalSessions / engagedMembers) : 0;

    const consultations = filteredEvents.filter(e => e["Service Source"] === "Consultation").length;
    const groups = filteredEvents.filter(e => e["Service Source"] === "Group Session").length;
    const labs = filteredEvents.filter(e => e["Service Source"] === "Lab / Diagnostic").length;
    const offlineVisits = filteredEvents.filter(e => e["Service Source"] === "Offline Visit / Consultation").length;

    const getRecurringUsers = (sourceType) => {
      const counts = {};
      filteredEvents.filter(ev => ev["Service Source"] === sourceType).forEach(ev => {
        const pid = ev["Patient ID"];
        if (pid) counts[pid] = (counts[pid] || 0) + 1;
      });
      return Object.values(counts).filter(c => c >= 2).length;
    };
    const recurringOffline = getRecurringUsers("Offline Visit / Consultation");
    const recurringOnline = getRecurringUsers("Consultation") + getRecurringUsers("Group Session");

    const cocoCount = filteredCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "COCO").length;
    const docoCount = filteredCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "DOCO").length;
    const b2bOnlineCount = filteredCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "B2B/Online").length;

    // Safeguard 8: Revenue is Net Price only (getRowRevenue helper)
    const getRowRevenue = (f) => {
      const status = f["Status"];
      const normStatus = String(status || "").trim().toLowerCase();
      if (normStatus === "cancelled" || normStatus === "refunded" || normStatus === "open") {
        return 0;
      }
      if (f["Revenue Amount"] !== undefined && f["Revenue Amount"] !== null && f["Revenue Amount"] !== "") {
        const val = Number(f["Revenue Amount"]);
        if (!isNaN(val)) return val;
      }
      return Number(f["Net Price"]) || 0;
    };

    const revOffline = filteredFinEvents.filter(f => f["Source Group"] === "OFFLINE_VISIT").reduce((sum, f) => sum + getRowRevenue(f), 0);
    const revLabReportOnly = filteredFinEvents.filter(f => f["Source Group"] === "NEW_LAB_REPORT").reduce((sum, f) => sum + getRowRevenue(f), 0);
    const revLab = filteredFinEvents.filter(f => ["EXISTING_LAB_DATA", "NEW_LAB_REPORT"].includes(f["Source Group"])).reduce((sum, f) => sum + getRowRevenue(f), 0);
    const totalRevenue = filteredFinEvents.reduce((sum, f) => sum + getRowRevenue(f), 0);
    const avgRevPerSession = totalSessions > 0 ? (totalRevenue / totalSessions) : 0;

    const activeCompanies = [...new Set(filteredCustomers.map(c => c["Company Name"]).filter(Boolean))].filter(co => !isExcludedCompany(co)).length;
    const activeClinics = [...new Set(filteredEvents.map(e => e["Clinic"]).filter(Boolean))].length;
    const activeDoctors = [...new Set(filteredEvents.map(e => e["Doctor / Expert"]).filter(Boolean))].length;

    const getTopValue = (arr, key) => {
      const counts = {};
      arr.forEach(item => {
        const val = item[key];
        if (val && !isNA(val)) {
          if (key === "Company Name" && isExcludedCompany(val)) return;
          counts[val] = (counts[val] || 0) + 1;
        }
      });
      return Object.keys(counts).sort((a,b) => counts[b] - counts[a])[0] || "NA";
    };

    const topCompany = getTopValue(filteredEvents, "Company Name");
    const topPlan = getTopValue(filteredPlans, "Plan Name");
    const topService = getTopValue(filteredEvents, "Service Name");
    const topDoctor = getTopValue(filteredEvents.filter(e => e["Service Source"] === "Consultation"), "Doctor / Expert");
    const topPathology = getTopValue(filteredEvents.filter(e => e["Service Source"] === "Lab / Diagnostic"), "Service Name");

    // KPI maps
    let kpis = {};
    if (activeTab === "EXECUTIVE_DASHBOARD") {
      kpis = {
        eligibleMembers: eligibleCount,
        uniqueUsersActivated: uniqueUsersActivated,
        totalActivatedPlans: filteredPlans.length,
        multiplePlanUsers: filteredMulti.length,
        engagedMembers: engagedMembers,
        engagementRate: engagementRate,
        totalSessions: totalSessions,
        avgSessionPerEngagedMember: avgSessions,
        totalOnlineUsers: [...new Set(filteredEvents.filter(ev => ["Consultation", "Group Session"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
        totalOfflineUsers: [...new Set(filteredEvents.filter(ev => ev["Service Source"] === "Offline Visit / Consultation").map(ev => ev["Patient ID"]))].length,
        totalGroupSessionUsers: [...new Set(filteredEvents.filter(ev => ev["Service Source"] === "Group Session").map(ev => ev["Patient ID"]))].length,
        totalLabUsers: [...new Set(filteredEvents.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
        totalUniqueConsultationUsers: [...new Set(filteredEvents.filter(ev => ["Consultation", "Offline Visit / Consultation"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
        totalUniqueLabUsers: [...new Set(filteredEvents.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
        totalRecurringUsersOffline: recurringOffline,
        totalRecurringUsersOnline: recurringOnline,
        totalConsultationSessions: consultations,
        totalGroupSessions: groups,
        totalLabSessions: labs,
        totalRevenueFromOfflinePatients: revOffline,
        totalRevenueFromLabPatients: revLab,
        labReportRevenue: revLabReportOnly,
        totalRevenue: totalRevenue,
        activeCompanies: activeCompanies,
        activeClinics: activeClinics,
        activeDoctors: activeDoctors,
        topCompanyUsingService: topCompany,
        topPlanSoldUsed: topPlan,
        topServiceUsed: topService,
        topTrafficSource: "Online Portals",
        topPerformingDoctor: topDoctor,
        topPathologyUsage: topPathology,
        cocoUsers: cocoCount,
        docoUsers: docoCount,
        b2bOnlineUsers: b2bOnlineCount
      };
    } else if (activeTab === "COMPANY_DASHBOARD") {
      kpis = {
        eligibleMembers: eligibleCount,
        uniqueUsersActivated: uniqueUsersActivated,
        totalActivatedPlans: filteredPlans.length,
        multiplePlanUsers: filteredMulti.length,
        engagedMembers: engagedMembers,
        unengagedMembers: unengagedMembers,
        engagementRate: engagementRate,
        totalSessions: totalSessions,
        avgSessionPerEngagedMember: avgSessions,
        consultationCount: consultations,
        groupSessionCount: groups,
        labTestCount: labs,
        offlineVisitCount: offlineVisits,
        labReportCount: revLabReportOnly > 0 ? filteredEvents.filter(e => e["Service Source"] === "Lab / Diagnostic" && e["Source Group"] === "NEW_LAB_REPORT").length : 0,
        activeClinics: activeClinics,
        activeDoctors: activeDoctors,
        relationshipUsers: filteredRel.length,
        singlePlanUsers: Math.max(0, uniqueUsersActivated - filteredMulti.length),
        totalRevenue: totalRevenue,
        averageRevenuePerSession: avgRevPerSession
      };
    } else if (activeTab === "DOCTOR_DASHBOARD") {
      const activeMonths = [...new Set(filteredEvents.map(e => e["Month Key"]).filter(Boolean))].length;
      
      // Optimize first and last service dates calculation using O(N) min/max scan
      let minDateObj = null;
      let maxDateObj = null;
      filteredEvents.forEach(e => {
        const dStr = e["Service Date"];
        if (dStr) {
          const t = new Date(dStr).getTime();
          if (!isNaN(t)) {
            if (!minDateObj || t < minDateObj.time) {
              minDateObj = { time: t, str: dStr };
            }
            if (!maxDateObj || t > maxDateObj.time) {
              maxDateObj = { time: t, str: dStr };
            }
          }
        }
      });
      const firstServiceDate = minDateObj ? minDateObj.str : "NA";
      const lastServiceDate = maxDateObj ? maxDateObj.str : "NA";

      // Optimize recurring users calculation using O(N) map matching
      const patientCounts = {};
      filteredEvents.forEach(e => {
        const id = e["Patient ID"];
        if (id) {
          patientCounts[id] = (patientCounts[id] || 0) + 1;
        }
      });
      let recurringCount = 0;
      for (const id in patientCounts) {
        if (patientCounts[id] >= 2) {
          recurringCount++;
        }
      }

      kpis = {
        totalPatientsChecked: totalSessions,
        uniquePatients: engagedMembers,
        totalRecurringUsers: recurringCount,
        totalLabTestUtilization: labs,
        totalConsultationSessionTaken: consultations + offlineVisits,
        consultationCount: consultations,
        groupSessionCount: groups,
        labTestCount: labs,
        offlineVisitCount: offlineVisits,
        totalRevenue: totalRevenue,
        averageRevenuePerSession: totalSessions > 0 ? (totalRevenue / totalSessions) : 0,
        firstServiceDate: firstServiceDate,
        lastServiceDate: lastServiceDate,
        topServiceCategory: getTopValue(filteredEvents, "Service Category"),
        topCompany: getTopValue(filteredEvents, "Company Name"),
        topClinic: getTopValue(filteredEvents, "Clinic"),
        avgSessionsPerActiveMonth: activeMonths > 0 ? (totalSessions / activeMonths) : (totalSessions / 3)
      };
    }

    const dataPeriod = getDataPeriod(filteredEvents, filteredPlans, filteredFinEvents);
    kpis.dataPeriod = dataPeriod;

    // Chart calculations
    const monthlyGroups = {};
    filteredEvents.forEach(ev => {
      const key = ev["Month Key"];
      if (isNA(key)) return;
      if (!monthlyGroups[key]) {
        monthlyGroups[key] = { total: 0, consult: 0, group: 0, lab: 0, offline: 0 };
      }
      monthlyGroups[key].total++;
      if (ev["Service Source"] === "Consultation") monthlyGroups[key].consult++;
      else if (ev["Service Source"] === "Group Session") monthlyGroups[key].group++;
      else if (ev["Service Source"] === "Lab / Diagnostic") monthlyGroups[key].lab++;
      else if (ev["Service Source"] === "Offline Visit / Consultation") monthlyGroups[key].offline++;
    });
    const chartMonthly = Object.keys(monthlyGroups).sort().map(k => ({
      "Month Key": k,
      "Total Sessions": monthlyGroups[k].total,
      "Consultation Count": monthlyGroups[k].consult,
      "Group Session Count": monthlyGroups[k].group,
      "Lab Test Count": monthlyGroups[k].lab,
      "Offline Visit Count": monthlyGroups[k].offline
    }));

    const servGroups = {};
    filteredEvents.forEach(ev => {
      const name = ev["Service Name"];
      if (isNA(name)) return;
      if (!servGroups[name]) servGroups[name] = { total: 0, pids: new Set() };
      servGroups[name].total++;
      servGroups[name].pids.add(ev["Patient ID"]);
    });
    const chartTopServices = Object.keys(servGroups).map(k => ({
      "Service Name": k,
      "Total Sessions": servGroups[k].total,
      "Unique Users": servGroups[k].pids.size
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8);

    const planSessionGroups = {};
    filteredEvents.forEach(ev => {
      const pName = ev._attributedPlanName;
      if (pName && !isNA(pName)) {
        planSessionGroups[pName] = (planSessionGroups[pName] || 0) + 1;
      }
    });
    const chartPlanWiseSessions = Object.keys(planSessionGroups).map(k => ({
      "Plan Name": k,
      "Total Sessions": planSessionGroups[k]
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 5);

    const catGroups = {};
    filteredEvents.forEach(ev => {
      const cat = ev["Service Category"] || "Other";
      if (isNA(cat)) return;
      catGroups[cat] = (catGroups[cat] || 0) + 1;
    });
    const chartCategorySplit = Object.keys(catGroups).map(k => ({
      "Service Category": k,
      "Total Sessions": catGroups[k],
      "% of Source Total": totalSessions > 0 ? (catGroups[k] / totalSessions) : 0
    }));

    const chartFunnel = [
      { "Funnel Stage": "Engaged Members", "Count": engagedMembers },
      { "Funnel Stage": "Unengaged Members", "Count": unengagedMembers }
    ];

    const overlapGroups = {};
    filteredMulti.forEach(u => {
      const combo = u["Plan Combination"];
      if (isNA(combo)) return;
      overlapGroups[combo] = (overlapGroups[combo] || 0) + 1;
    });
    const chartMultiPlan = Object.keys(overlapGroups).map(k => ({
      "Plan Combination": k,
      "User Count": overlapGroups[k],
      "% of Activated Users": uniqueUsersActivated > 0 ? (overlapGroups[k] / uniqueUsersActivated) : 0
    })).sort((a,b) => b["User Count"] - a["User Count"]).slice(0, 5);

    const heatmapGroups = {};
    filteredEvents.forEach(ev => {
      const serv = ev["Service Name"];
      if (isNA(serv)) return;
      const pName = ev._attributedPlanName;
      if (pName && !isNA(pName)) {
        const key = `${pName}||${serv}`;
        if (!heatmapGroups[key]) {
          heatmapGroups[key] = { "Plan Name": pName, "Service Name": serv, "Total Sessions": 0 };
        }
        heatmapGroups[key]["Total Sessions"]++;
      }
    });
    const chartHeatmap = Object.values(heatmapGroups);

    const relGroups = {};
    filteredCustomers.forEach(cust => {
      const rel = cust["Relationship Type"] || "Self";
      relGroups[rel] = (relGroups[rel] || 0) + 1;
    });
    const chartRel = Object.keys(relGroups).map(k => ({
      "Relationship Type": k,
      "Unique Users": relGroups[k],
      "% of Eligible Members": eligibleCount > 0 ? (relGroups[k] / eligibleCount) : 0
    }));

    const planCountGroups = {};
    filteredPlans.forEach(p => {
      const pName = p["Plan Name"];
      if (pName && !isNA(pName)) {
        if (!planCountGroups[pName]) planCountGroups[pName] = { users: new Set(), plans: 0, engaged: new Set(), cat: p["Plan Category"] };
        planCountGroups[pName].plans++;
        planCountGroups[pName].users.add(p["Patient ID"]);
      }
    });
    filteredEvents.forEach(ev => {
      const patId = ev["Patient ID"];
      const pName = ev._attributedPlanName;
      if (pName && planCountGroups[pName]) {
        planCountGroups[pName].engaged.add(patId);
      }
    });
    const chartTopPlans = Object.keys(planCountGroups).map(k => ({
      "Plan Name": k,
      "Plan Category": planCountGroups[k].cat,
      "Total Users": planCountGroups[k].users.size,
      "Total Plans": planCountGroups[k].plans,
      "Engaged Users": planCountGroups[k].engaged.size
    })).sort((a,b) => b["Total Plans"] - a["Total Plans"]).slice(0, 5);

    const companyStats = {};
    filteredCustomers.forEach(c => {
      const co = c["Company Name"];
      if (co && !isExcludedCompany(co)) {
        if (!companyStats[co]) companyStats[co] = { eligible: 0, activated: 0, engaged: 0, sessions: 0, revenue: 0 };
        companyStats[co].eligible++;
        if (c["Is Activated User"] === "Yes") companyStats[co].activated++;
        if (c["Is Engaged User"] === "Yes") companyStats[co].engaged++;
        companyStats[co].sessions += (c["Total Sessions"] || 0);
      }
    });
    filteredFinEvents.forEach(f => {
      const co = f["Company Name"];
      if (co && companyStats[co] && !isExcludedCompany(co)) {
        companyStats[co].revenue += getRowRevenue(f);
      }
    });
    const chartTopCompanies = Object.keys(companyStats).map(k => ({
      "Company Name": k,
      "Eligible Members": companyStats[k].eligible,
      "Activated Users": companyStats[k].activated,
      "Engaged Users": companyStats[k].engaged,
      "Total Sessions": companyStats[k].sessions,
      "Revenue": companyStats[k].revenue
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8);

    const cocoClinics = {};
    filteredEvents.filter(ev => ev["Clinic Type (DOCO/COCO/Online)"] === "COCO").forEach(ev => {
      const cl = ev["Clinic"] || "NA";
      if (!cocoClinics[cl]) cocoClinics[cl] = { clinic: cl, pids: new Set(), sessions: 0, rev: 0 };
      cocoClinics[cl].sessions++;
      cocoClinics[cl].pids.add(ev["Patient ID"]);
    });
    filteredFinEvents.filter(f => f["Clinic Type (DOCO/COCO/Online)"] === "COCO").forEach(f => {
      const cl = f["Clinic"] || "NA";
      if (cocoClinics[cl]) cocoClinics[cl].rev += getRowRevenue(f);
    });
    const chartCocoClinics = Object.values(cocoClinics).map(c => ({
      "Clinic Name": c.clinic,
      "Unique Users": c.pids.size,
      "Total Sessions": c.sessions,
      "Revenue": c.rev
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]);

    const docoClinics = {};
    filteredEvents.filter(ev => ev["Clinic Type (DOCO/COCO/Online)"] === "DOCO").forEach(ev => {
      const cl = ev["Clinic"] || "NA";
      if (!docoClinics[cl]) docoClinics[cl] = { clinic: cl, pids: new Set(), sessions: 0, rev: 0 };
      docoClinics[cl].sessions++;
      docoClinics[cl].pids.add(ev["Patient ID"]);
    });
    filteredFinEvents.filter(f => f["Clinic Type (DOCO/COCO/Online)"] === "DOCO").forEach(f => {
      const cl = f["Clinic"] || "NA";
      if (docoClinics[cl]) docoClinics[cl].rev += getRowRevenue(f);
    });
    const chartDocoClinics = Object.values(docoClinics).map(c => ({
      "Clinic Name": c.clinic,
      "Unique Users": c.pids.size,
      "Total Sessions": c.sessions,
      "Revenue": c.rev
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 5);

    const labTestCounts = {};
    filteredEvents.filter(ev => ev["Service Source"] === "Lab / Diagnostic").forEach(ev => {
      const test = ev["Service Name"] || "NA";
      if (!labTestCounts[test]) labTestCounts[test] = { test, sessions: 0, pids: new Set(), rev: 0 };
      labTestCounts[test].sessions++;
      labTestCounts[test].pids.add(ev["Patient ID"]);
    });
    filteredFinEvents.filter(f => f["Service Source"] === "Lab / Diagnostic").forEach(f => {
      const test = f["Service Name"] || "NA";
      if (labTestCounts[test]) labTestCounts[test].rev += getRowRevenue(f);
    });
    const chartTopLabTests = Object.values(labTestCounts).map(l => ({
      "Lab Test Name": l.test,
      "Total Sessions": l.sessions,
      "Unique Users": l.pids.size,
      "Revenue": l.rev
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 5);

    const groupSessionCounts = {};
    filteredEvents.filter(ev => ev["Service Source"] === "Group Session").forEach(ev => {
      const s = ev["Service Name"] || "NA";
      if (!groupSessionCounts[s]) groupSessionCounts[s] = { s, sessions: 0, pids: new Set() };
      groupSessionCounts[s].sessions++;
      groupSessionCounts[s].pids.add(ev["Patient ID"]);
    });
    const chartTopGroupSessions = Object.values(groupSessionCounts).map(g => ({
      "Group Session Name": g.s,
      "Total Sessions": g.sessions,
      "Unique Users": g.pids.size
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8);

    const docConsultCounts = {};
    filteredEvents.filter(ev => ["Consultation", "Offline Visit / Consultation"].includes(ev["Service Source"])).forEach(ev => {
      const d = ev["Doctor / Expert"];
      if (d && !isNA(d)) {
        if (!docConsultCounts[d]) docConsultCounts[d] = { name: d, clinic: ev["Clinic"] || "NA", sessions: 0, rev: 0 };
        docConsultCounts[d].sessions++;
      }
    });
    filteredFinEvents.filter(f => ["Consultation", "Offline Visit / Consultation"].includes(f["Service Source"])).forEach(f => {
      const d = f["Doctor / Expert"];
      if (d && docConsultCounts[d]) {
        docConsultCounts[d].rev += getRowRevenue(f);
      }
    });
    const chartTopDocConsults = Object.values(docConsultCounts).map(d => ({
      "Doctor Name": d.name,
      "Clinic": d.clinic,
      "Total Consultations": d.sessions,
      "Revenue": d.rev
    })).sort((a,b) => b["Total Consultations"] - a["Total Consultations"]).slice(0, 5);

    const docLabCounts = {};
    filteredEvents.filter(ev => ev["Service Source"] === "Lab / Diagnostic").forEach(ev => {
      const d = ev["Doctor / Expert"];
      if (d && !isNA(d)) {
        if (!docLabCounts[d]) docLabCounts[d] = { name: d, clinic: ev["Clinic"] || "NA", sessions: 0, rev: 0 };
        docLabCounts[d].sessions++;
      }
    });
    filteredFinEvents.filter(f => f["Service Source"] === "Lab / Diagnostic").forEach(f => {
      const d = f["Doctor / Expert"];
      if (d && docLabCounts[d]) {
        docLabCounts[d].rev += getRowRevenue(f);
      }
    });
    const chartTopDocLabs = Object.values(docLabCounts).map(d => ({
      "Doctor Name": d.name,
      "Clinic": d.clinic,
      "Total Lab Tests": d.sessions,
      "Lab Revenue": d.rev
    })).sort((a,b) => b["Total Lab Tests"] - a["Total Lab Tests"]).slice(0, 5);

    const monthlyRev = {};
    filteredFinEvents.forEach(f => {
      const svcDate = f["Service Date"];
      const key = svcDate ? svcDate.substring(0, 7) : "";
      if (key) {
        monthlyRev[key] = (monthlyRev[key] || 0) + getRowRevenue(f);
      }
    });
    const chartRevenueMonthly = Object.keys(monthlyRev).sort().map(k => ({
      "Month Key": k,
      "Revenue": monthlyRev[k]
    }));

    const categoryRev = {};
    filteredFinEvents.forEach(f => {
      const cat = f["Service Category"] || "Other";
      if (!isNA(cat)) {
        categoryRev[cat] = (categoryRev[cat] || 0) + getRowRevenue(f);
      }
    });
    const chartRevenueCategory = Object.keys(categoryRev).map(k => ({
      "Service Category": k,
      "Revenue": categoryRev[k]
    }));

    const clinicTypeSplitMap = {};
    filteredEvents.forEach(ev => {
      const ct = ev["Clinic Type (DOCO/COCO/Online)"] || "Other";
      clinicTypeSplitMap[ct] = (clinicTypeSplitMap[ct] || 0) + 1;
    });
    const chartClinicTypeSplit = Object.keys(clinicTypeSplitMap).map(k => ({
      "Clinic Type": k,
      "Total Sessions": clinicTypeSplitMap[k]
    }));

    const patientTypeSplitMap = {};
    filteredCustomers.forEach(c => {
      const pt = c["Patient Type"] || "Other";
      patientTypeSplitMap[pt] = (patientTypeSplitMap[pt] || 0) + 1;
    });
    const chartPatientTypeSplit = Object.keys(patientTypeSplitMap).map(k => ({
      "Patient Type": k,
      "Unique Users": patientTypeSplitMap[k]
    }));

    const docMonthlyTrend = [];
    const docServiceSplit = [];
    const docPatientTypeSplit = [];
    const docLabTestUtilization = [];
    const docRevenueTrend = [];

    if (activeTab === "DOCTOR_DASHBOARD") {
      const docTrendMap = {};
      const docServMap = {};
      const docPatTypeMap = {};
      const docLabMap = {};

      filteredEvents.forEach(ev => {
        const k = ev["Month Key"];
        if (k) {
          if (!docTrendMap[k]) docTrendMap[k] = { sessions: 0, pids: new Set(), rev: 0 };
          docTrendMap[k].sessions++;
          docTrendMap[k].pids.add(ev["Patient ID"]);
        }

        const cat = ev["Service Category"] || "Other";
        docServMap[cat] = (docServMap[cat] || 0) + 1;

        const pt = ev["Patient Type"] || "NA";
        docPatTypeMap[pt] = (docPatTypeMap[pt] || 0) + 1;

        if (ev["Service Source"] === "Lab / Diagnostic") {
          const test = ev["Service Name"] || "NA";
          docLabMap[test] = (docLabMap[test] || 0) + 1;
        }
      });

      filteredFinEvents.forEach(f => {
        const svcDate = f["Service Date"];
        const k = svcDate ? svcDate.substring(0, 7) : "";
        if (k && docTrendMap[k]) {
          docTrendMap[k].rev += getRowRevenue(f);
        }
      });

      Object.keys(docTrendMap).sort().forEach(k => {
        docMonthlyTrend.push({ "Month Key": k, "Total Sessions": docTrendMap[k].sessions, "Unique Patients": docTrendMap[k].pids.size, "Revenue": docTrendMap[k].rev });
        docRevenueTrend.push({ "Month Key": k, "Revenue": docTrendMap[k].rev });
      });
      Object.keys(docServMap).forEach(cat => {
        docServiceSplit.push({ "Service Category": cat, "Total Sessions": docServMap[cat], "% of Doctor Total": totalSessions > 0 ? (docServMap[cat] / totalSessions) : 0 });
      });
      Object.keys(docPatTypeMap).forEach(pt => {
        docPatientTypeSplit.push({ "Patient Type": pt, "Total Sessions": docPatTypeMap[pt] });
      });
      Object.keys(docLabMap).sort((a, b) => docLabMap[b] - docLabMap[a]).slice(0, 5).forEach(test => {
        docLabTestUtilization.push({ "Lab Test Name": test, "Total Sessions": docLabMap[test] });
      });
    }

    const chartOnlineOffline = [
      { name: "Online consultations", value: consultations },
      { name: "Group sessions", value: groups },
      { name: "Offline consult / visits", value: offlineVisits },
      { name: "Diagnostic tests", value: labs }
    ].filter(x => x.value > 0);

    const docUtilMap = {};
    filteredEvents.forEach(ev => {
      const d = ev["Doctor / Expert"];
      if (d && !isNA(d)) {
        docUtilMap[d] = (docUtilMap[d] || 0) + 1;
      }
    });
    const chartDocUtilization = Object.keys(docUtilMap).map(k => ({
      "Doctor / Expert": k,
      "Total Sessions": docUtilMap[k]
    })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8);

    return {
      kpis,
      chartMonthly,
      chartTopServices,
      chartPlanWiseSessions,
      chartCategorySplit,
      chartFunnel,
      chartMultiPlan,
      chartHeatmap,
      chartRel,
      chartTopPlans,
      chartTopCompanies,
      chartCocoClinics,
      chartDocoClinics,
      chartTopLabTests,
      chartTopGroupSessions,
      chartTopDocConsults,
      chartTopDocLabs,
      chartRevenueMonthly,
      chartRevenueCategory,
      chartClinicTypeSplit,
      chartPatientTypeSplit,
      docMonthlyTrend,
      docServiceSplit,
      docPatientTypeSplit,
      docLabTestUtilization,
      docRevenueTrend,
      chartOnlineOffline,
      chartDocUtilization
    };
  };

  // Debounced filters state
  const [debouncedFilters, setDebouncedFilters] = useState({
    selectedCompany: "All Companies",
    selectedClinic: "All Clinics",
    selectedDoctor: "All Doctors",
    selectedMonth: "All Months",
    selectedYear: "All Years",
    selectedPlan: "All Plans",
    selectedPlanCategory: "All Categories",
    selectedServiceCategory: "All Categories",
    selectedService: "All Services",
    selectedClinicType: "All Types",
    selectedPatientType: "All Types",
    selectedOnlineOffline: "All"
  });

  useEffect(() => {
    setIsDashboardLoading(true);
    const timer = setTimeout(() => {
      setDebouncedFilters({
        selectedCompany,
        selectedClinic,
        selectedDoctor,
        selectedMonth,
        selectedYear,
        selectedPlan,
        selectedPlanCategory,
        selectedServiceCategory,
        selectedService,
        selectedClinicType,
        selectedPatientType,
        selectedOnlineOffline
      });
    }, 250); // 250ms debounce
    return () => clearTimeout(timer);
  }, [
    selectedCompany,
    selectedClinic,
    selectedDoctor,
    selectedMonth,
    selectedYear,
    selectedPlan,
    selectedPlanCategory,
    selectedServiceCategory,
    selectedService,
    selectedClinicType,
    selectedPatientType,
    selectedOnlineOffline
  ]);

  // Caching mechanism
  const chartCache = useRef(new Map());

  useEffect(() => {
    chartCache.current.clear();
  }, [processedData]);

  const [dashboardData, setDashboardData] = useState({ kpis: {}, charts: {} });
  const activeCalculationId = useRef(0);

  useEffect(() => {
    if (!processedData) return;

    setIsDashboardLoading(true);
    const calcId = ++activeCalculationId.current;

    const timer = setTimeout(() => {
      try {
        if (calcId !== activeCalculationId.current) return;

        const activeFilters = getActiveFilters(activeDashboardTab, debouncedFilters);
        const {
          UNIQUE_CUSTOMERS = [],
          PLAN_INSTANCE_MASTER = [],
          SERVICE_EVENT_MASTER = [],
          FINANCIAL_EVENT_MASTER = [],
          MULTIPLE_PLAN_USERS = [],
          RELATIONSHIP_USERS = []
        } = processedData.sheets;


        const cacheKey = `${activeDashboardTab}||${JSON.stringify(activeFilters)}`;
        if (chartCache.current.has(cacheKey)) {
          setDashboardData(chartCache.current.get(cacheKey));
          setIsDashboardLoading(false);
          return;
        }

        const events = SERVICE_EVENT_MASTER.filter(ev => matchesEvent(ev, activeDashboardTab, activeFilters));
        const customers = UNIQUE_CUSTOMERS.filter(c => matchesCustomer(c, activeDashboardTab, activeFilters));
        const plans = PLAN_INSTANCE_MASTER.filter(p => matchesPlan(p, activeDashboardTab, activeFilters));
        const financials = FINANCIAL_EVENT_MASTER.filter(f => matchesFin(f, activeDashboardTab, activeFilters));

        const filteredMulti = MULTIPLE_PLAN_USERS.filter(u => {
          if (u["Company Name"] && isExcludedCompany(u["Company Name"])) return false;
          if (activeDashboardTab === "EXECUTIVE_DASHBOARD" || activeDashboardTab === "COMPANY_DASHBOARD") {
            if (activeFilters.selectedCompany !== "All Companies" && u["Company Name"] !== activeFilters.selectedCompany) return false;
          }
          if (activeDashboardTab === "EXECUTIVE_DASHBOARD") {
            if (activeFilters.selectedPatientType !== "All Types" && u["Patient Type"] !== activeFilters.selectedPatientType) return false;
          }
          return true;
        });

        const filteredRel = RELATIONSHIP_USERS.filter(r => {
          if (r["Company Name"] && isExcludedCompany(r["Company Name"])) return false;
          if (activeDashboardTab === "EXECUTIVE_DASHBOARD" || activeDashboardTab === "COMPANY_DASHBOARD") {
            if (activeFilters.selectedCompany !== "All Companies" && r["Company Name"] !== activeFilters.selectedCompany) return false;
          }
          return true;
        });

        const result = computeDashboardMetrics(events, customers, plans, financials, filteredMulti, filteredRel, activeDashboardTab, activeFilters);

        if (calcId !== activeCalculationId.current) return;
        chartCache.current.set(cacheKey, result);
        setDashboardData(result);
        setIsDashboardLoading(false);
      } catch (err) {
        console.error("Dashboard calculation error:", err);
        if (calcId === activeCalculationId.current) {
          setIsDashboardLoading(false);
        }
      }
    }, 50);

    return () => clearTimeout(timer);
  }, [processedData, activeDashboardTab, debouncedFilters]);

  // Lazy-render secondary charts
  const [renderSecondaryCharts, setRenderSecondaryCharts] = useState(false);

  useEffect(() => {
    setRenderSecondaryCharts(false);
    const timer = setTimeout(() => {
      setRenderSecondaryCharts(true);
    }, 400); // Lazy-render delay of 400ms
    return () => clearTimeout(timer);
  }, [activeDashboardTab, debouncedFilters]);

  useEffect(() => {
    const mapping = {
      "EXECUTIVE_DASHBOARD": "executive",
      "COMPANY_DASHBOARD": "company",
      "DOCTOR_DASHBOARD": "doctor"
    };
    const key = mapping[activeDashboardTab] || "executive";
    const allowedKeys = FILTERS_BY_DASHBOARD[key] || [];

    // Reset only filters that are not allowed for the selected dashboard
    if (!allowedKeys.includes("selectedDoctor")) setSelectedDoctor("All Doctors");
    if (!allowedKeys.includes("selectedServiceCategory")) setSelectedServiceCategory("All Categories");
    if (!allowedKeys.includes("selectedClinicType")) setSelectedClinicType("All Types");
    if (!allowedKeys.includes("selectedClinic")) setSelectedClinic("All Clinics");
    if (!allowedKeys.includes("selectedMonth")) setSelectedMonth("All Months");
    if (!allowedKeys.includes("selectedYear")) setSelectedYear("All Years");
    if (!allowedKeys.includes("selectedCompany")) setSelectedCompany("All Companies");
    if (!allowedKeys.includes("selectedPlan")) setSelectedPlan("All Plans");
    if (!allowedKeys.includes("selectedPlanCategory")) setSelectedPlanCategory("All Categories");
    if (!allowedKeys.includes("selectedService")) setSelectedService("All Services");
    if (!allowedKeys.includes("selectedPatientType")) setSelectedPatientType("All Types");
    if (!allowedKeys.includes("selectedOnlineOffline")) setSelectedOnlineOffline("All");


  }, [activeDashboardTab, processedData]);

  return (
    <div className="app-container">
      
      {/* Brand logo header with NO gradients */}
      <header className="app-header">
        <div className="logo-container">
          <span className="logo-badge" style={{ background: '#BC1B23', color: '#FFFFFF', boxShadow: 'none' }}>NEWMI ENTERPRISE PIPELINE</span>
          <span style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>v2.0 MVP</span>
        </div>
        <h1 className="app-title" style={{ background: 'none', WebkitBackgroundClip: 'unset', WebkitTextFillColor: 'unset', color: '#BC1B23' }}>Newmi Data Cleaner & Pipeline</h1>
        <p className="app-subtitle">
          Modular multi-file uploader, column fingerprint schema recognition, sequential plan-mapping rows explosion, and diagnostics data validator.
        </p>
      </header>

      {/* 1. Upload section */}
      {viewMode === "UPLOAD" && (
        <section className="glass-panel">
        <div className="flex-between mb-2" style={{ borderBottom: '1px solid #EDE1CC', paddingBottom: '0.75rem' }}>
          <h2 className="panel-title" style={{ margin: 0 }}>
            <i>📂</i> 1. Multi-File Ingestion Configuration
          </h2>
          {uploadedFiles.length > 0 && (
            <button onClick={handleResetWorkspace} className="btn-secondary">
              Reset Workspace
            </button>
          )}
        </div>
        
        <div className="upload-grid">
          <div 
            className={`drop-zone ${dragging ? 'dragging' : ''}`}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            onClick={triggerFileInput}
          >
            <div className="drop-icon-container">
              <svg className="drop-icon-svg" viewBox="0 0 24 24">
                <path d="M19.35 10.04C18.67 6.59 15.64 4 12 4 9.11 4 6.6 5.64 5.35 8.04 2.34 8.36 0 10.91 0 14c0 3.31 2.69 6 6 6h13c2.76 0 5-2.24 5-5 0-2.64-2.05-4.78-4.65-4.96zM14 13v4h-4v-4H7l5-5 5 5h-3z"/>
              </svg>
            </div>
            <div className="drop-text">
              <h4>Drag & Drop Excel files here</h4>
              <p>Supports multiple .xlsx, .xls, .xlsm files | Fast column fingerprint schema mapping</p>
            </div>
            <input 
              type="file" 
              ref={fileInputRef} 
              className="file-input" 
              multiple 
              onChange={handleFileChange} 
              accept=".xlsx, .xls, .xlsm"
            />
          </div>

          {/* Files List status cards */}
          <div className="files-status-list" style={{ maxHeight: '320px', overflowY: 'auto' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '0.75rem', padding: '0.35rem 0' }}>
              <span style={{ fontSize: '0.85rem', fontWeight: '600', color: 'var(--text-secondary)' }}>Evaluation Date:</span>
              <span style={{ fontSize: '0.9rem', fontWeight: '600', color: '#434343', background: '#EDE1CC', padding: '0.25rem 0.75rem', borderRadius: '4px' }}>
                {(() => {
                  if (!asOfDate) return "";
                  const parts = asOfDate.split("-");
                  return parts.length === 3 ? `${parts[2]}-${parts[1]}-${parts[0]}` : asOfDate;
                })()}
              </span>
            </div>

            {uploadedFiles.map((file, idx) => {
              const fileIndexEntry = processedData?.sheets?.SOURCE_FILE_INDEX?.find(f => f.name === file.name);
              const isNeedsReview = fileIndexEntry?.status === "Needs Review" || file.detectedType === 'UNKNOWN';
              const borderLeftColor = isNeedsReview ? '3px solid var(--danger)' : '3px solid var(--success)';
              
              return (
                <div key={idx} className="file-card" style={{ borderLeft: borderLeftColor, padding: '0.65rem 0.85rem' }}>
                  <div className="file-card-info">
                    <div className="file-card-details">
                      <div className="file-card-name" style={{ fontSize: '0.82rem' }}>{file.name}</div>
                      <div className="file-card-meta" style={{ fontSize: '0.72rem' }}>
                        Group: <strong style={{ color: '#BC1B23' }}>{file.detectedType}</strong> | Size: {file.size} | Rows: {file.rows.length}
                        {fileIndexEntry?.error && (
                          <div style={{ color: 'var(--danger)', marginTop: '0.25rem', fontWeight: '500' }}>
                            ⚠ {fileIndexEntry.error}
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                  <button onClick={() => deleteFile(idx)} className="delete-btn">×</button>
                </div>
              );
            })}
            
            {uploadedFiles.length === 0 && (
              <div style={{ textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.8rem', padding: '1rem' }}>
                Awaiting spreadsheets uploads...
              </div>
            )}
          </div>
        </div>

        {errorMsg && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            width: '100vw',
            height: '100vh',
            background: 'rgba(67, 67, 67, 0.4)',
            backdropFilter: 'blur(3px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 9999
          }}>
            <div className="glass-panel" style={{
              width: '90%',
              maxWidth: '480px',
              background: '#FFFDFA',
              borderRadius: '8px',
              border: '2px solid #BC1B23',
              padding: '1.5rem',
              position: 'relative',
              boxShadow: '0 20px 25px -5px rgba(0,0,0,0.15)'
            }}>
              <button 
                onClick={() => setErrorMsg("")} 
                style={{
                  position: 'absolute',
                  top: '0.75rem',
                  right: '0.75rem',
                  background: 'none',
                  border: 'none',
                  fontSize: '1.5rem',
                  cursor: 'pointer',
                  color: '#434343',
                  fontWeight: '700'
                }}
              >
                &times;
              </button>
              <div style={{ display: 'flex', gap: '1rem', alignItems: 'flex-start' }}>
                <span style={{ fontSize: '2.25rem' }}>❌</span>
                <div style={{ flex: 1 }}>
                  <h3 style={{ margin: 0, color: '#BC1B23', fontSize: '1.15rem', fontWeight: '700' }}>Ingestion Validation Warning</h3>
                  <p style={{ marginTop: '0.75rem', color: '#434343', fontSize: '0.9rem', lineHeight: '1.45', whiteSpace: 'pre-wrap' }}>{errorMsg}</p>
                </div>
              </div>
              <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: '1.5rem', gap: '0.5rem' }}>
                <button 
                  onClick={() => setErrorMsg("")} 
                  className="btn-primary"
                  style={{
                    background: '#BC1B23',
                    color: 'white',
                    border: 'none',
                    borderRadius: '4px',
                    padding: '0.5rem 1.25rem',
                    cursor: 'pointer',
                    fontWeight: '600',
                    fontSize: '0.85rem'
                  }}
                >
                  Close
                </button>
              </div>
            </div>
          </div>
        )}

        {isProcessing && (
          <div className="mt-2">
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.8rem', color: 'var(--text-secondary)', marginBottom: '0.35rem' }}>
              <span>Phase: {progressPhase}</span>
              <span>{progressPercent}%</span>
            </div>
            <div style={{ background: 'rgba(67, 67, 67, 0.05)', height: '6px', borderRadius: '4px', overflow: 'hidden' }}>
              <div style={{ background: 'var(--primary)', width: `${progressPercent}%`, height: '100%' }}></div>
            </div>
          </div>
        )}

        <div className="action-container mt-2" style={{ display: 'flex', gap: '1rem', flexWrap: 'wrap', justifyContent: 'center' }}>
          <button 
            onClick={handleProcessData} 
            disabled={uploadedFiles.length === 0 || isProcessing}
            className="btn-primary"
            style={{ width: '100%', maxWidth: '380px' }}
          >
            {isProcessing ? "Processing inside Web Worker..." : "⚡ Run Cleaning & Pipeline"}
          </button>
          {processedData && !isProcessing && (
            <button 
              onClick={() => setViewMode("DASHBOARD")}
              className="btn-secondary"
              style={{ width: '100%', maxWidth: '380px', background: '#EDE1CC', border: '1px solid #EDE1CC', fontWeight: '700' }}
            >
              📊 View Existing Analysis Results
            </button>
          )}
        </div>
      </section>
      )}

      {/* Duplicate detection overlay dialog */}
      {showDuplicateModal && (
        <div style={{
          position: 'fixed', top: 0, left: 0, width: '100vw', height: '100vh', 
          background: 'rgba(67, 67, 67, 0.4)', zIndex: 9999, display: 'flex', 
          alignItems: 'center', justifyContent: 'center'
        }}>
          <div className="glass-panel" style={{ width: '90%', maxWidth: '400px', background: '#FFFDFA', textAlign: 'center' }}>
            <h3 style={{ fontFamily: 'var(--font-title)', color: '#BC1B23', marginBottom: '1rem' }}>Duplicate File Detected</h3>
            <p style={{ fontSize: '0.9rem', color: '#434343', marginBottom: '1.5rem' }}>
              One or more of the selected files appear to have already been uploaded. Do you want to overwrite or skip them?
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '1rem' }}>
              <button onClick={handleOverwriteDuplicate} className="btn-primary">Overwrite</button>
              <button onClick={handleSkipDuplicate} className="btn-secondary">Skip</button>
            </div>
          </div>
        </div>
      )}

      {/* circular comet loading animation */}
      {isRefreshing && (
        <div className="comet-loader-container">
          <div className="comet-spinner"></div>
          <span className="comet-loader-text">Loading / Refreshing. Please wait. Thank You</span>
        </div>
      )}

      {/* 2. Validation Panel */}
      {viewMode === "DASHBOARD" && processedData && !isRefreshing && (
        <>
          <div style={{ display: 'flex', justifyContent: 'flex-start', marginBottom: '1.25rem' }}>
            <button 
              onClick={() => setViewMode("UPLOAD")}
              className="btn-secondary"
              style={{ 
                display: 'flex', 
                alignItems: 'center', 
                gap: '0.5rem', 
                background: '#EDE1CC', 
                border: '1px solid #EDE1CC', 
                fontWeight: '700', 
                padding: '0.65rem 1.25rem',
                cursor: 'pointer',
                borderRadius: '6px',
                transition: 'all 0.2s ease-in-out'
              }}
              onMouseOver={(e) => { e.currentTarget.style.background = '#e3d4bc'; }}
              onMouseOut={(e) => { e.currentTarget.style.background = '#EDE1CC'; }}
            >
              ← Back to Ingestion Configuration
            </button>
          </div>
          <section className="glass-panel">
          <div className="validation-header">
            <h2 className="panel-title" style={{ margin: 0 }}>✓ Ingestion Validation Summary</h2>
            <div className="global-status-badge passed">COMPLETED</div>
          </div>
          <div className="validation-grid">
            <div className="validation-card">
              <span className="validation-card-title">Cleaned Sheets Row Counts</span>
              <div className="validation-stats mt-1">
                <div className="val-row"><span className="val-label">Sheet1 Online Consultations</span><span className="val-value">{processedData.validation.originalCounts.sheet1}</span></div>
                <div className="val-row"><span className="val-label">Sheet2 Group Sessions</span><span className="val-value">{processedData.validation.originalCounts.sheet2}</span></div>
                <div className="val-row"><span className="val-label">Sheet3 Patient / Profile / Plan</span><span className="val-value">{processedData.validation.originalCounts.sheet3}</span></div>
                {(() => {
                  const count4 = processedData.validation.originalCounts.sheet4 || 0;
                  const count5 = processedData.validation.originalCounts.sheet5 || 0;
                  if (count4 > 0) {
                    return <div className="val-row"><span className="val-label">Sheet4 Existing Lab Orders</span><span className="val-value">{count4}</span></div>;
                  } else {
                    return <div className="val-row"><span className="val-label">Sheet4 New Lab Report</span><span className="val-value">{count5}</span></div>;
                  }
                })()}
                <div className="val-row"><span className="val-label">Sheet5 Offline Visits</span><span className="val-value">{processedData.validation.originalCounts.sheet6}</span></div>
              </div>
            </div>

            <div className="validation-card">
              <span className="validation-card-title">Deduplication & Anomalies</span>
              <div className="validation-stats mt-1">
                <div className="val-row"><span className="val-label">Duplicates Filtered</span><span className="val-value warning">{processedData.validation.duplicateExactRemoved}</span></div>
                <div className="val-row"><span className="val-label">Unmatched Service Bookings</span><span className="val-value warning">{processedData.validation.totalUnmatchedPlans}</span></div>
                <div className="val-row"><span className="val-label">Blank Patient IDs Mapped</span><span className="val-value warning">{processedData.validation.totalBlankIds}</span></div>
                <div className="val-row"><span className="val-label">Blank Corporate Fields Mapped</span><span className="val-value warning">{processedData.validation.totalBlankCompanies}</span></div>
              </div>
            </div>
          </div>
          
          {/* Master File Exports */}
          <div style={{ borderTop: '1px solid #EDE1CC', paddingTop: '1.5rem', marginTop: '1.5rem' }}>
            <span style={{ fontSize: '0.95rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '1rem' }}>
              Download processed workbook deliverables:
            </span>
            <div style={{ display: 'flex', gap: '1rem', flexWrap: 'wrap' }}>
              <button onClick={handleDownloadCleanedOutput} className="btn-primary" style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', padding: '0.65rem 1.5rem', background: '#8BB2A0' }}>
                <i>📥</i> Download Cleaned_Output.xlsx
              </button>
              <button onClick={handleDownloadMasterPipeline} className="btn-primary" style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', padding: '0.65rem 1.5rem', background: '#BC1B23' }}>
                <i>📥</i> Download Newmi_Master_Pipeline_Output.xlsx
              </button>
            </div>
          </div>
        </section>
        </>
      )}

      {/* 3. Dashboard selector tab panels */}
      {viewMode === "DASHBOARD" && processedData && !isRefreshing && (
        <section className="glass-panel">
          {processedData.masterBlocked ? (
            <div className="alert-box warning" style={{ margin: 0 }}>
              <span className="alert-box-icon">⚠</span>
              <div className="alert-box-content">
                <h4 style={{ color: '#BC1B23', fontWeight: 'bold' }}>Master Pipeline Blocked</h4>
                <p>
                  The Master Pipeline dashboards (KPIs and charts) are blocked because of missing required files:
                  <ul style={{ margin: '0.5rem 0 0 1.25rem', padding: 0 }}>
                    {processedData.blockingMessages && processedData.blockingMessages.map((msg, i) => (
                      <li key={i} style={{ marginTop: '0.25rem' }}>{msg}</li>
                    ))}
                  </ul>
                </p>
              </div>
              <div className="flex-between mt-2" style={{ borderTop: '1px solid #EDE1CC', paddingTop: '1.5rem', flexWrap: 'wrap', gap: '1rem', width: '100%' }}>
                <span style={{ fontSize: '0.9rem', color: 'var(--text-secondary)' }}>Download partial cleaned workbook deliverables:</span>
                <button onClick={handleDownloadCleanedOutput} className="btn-primary" style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', padding: '0.65rem 1.5rem', background: '#8BB2A0' }}>
                  <i>📥</i> Download Cleaned_Output.xlsx
                </button>
              </div>
            </div>
          ) : (
            <>
              {/* Tab Navigation */}
              <div className="validation-header" style={{ borderBottom: '1px solid #EDE1CC', paddingBottom: '1rem', marginBottom: '1.5rem' }}>
                <div className="tabs-navigation" style={{ margin: 0, borderBottom: 'none' }}>
                  {[
                    { key: "EXECUTIVE_DASHBOARD", name: "Executive Dashboard" },
                    { key: "COMPANY_DASHBOARD", name: "Company Dashboard" },
                    { key: "DOCTOR_DASHBOARD", name: "Doctor Dashboard" }
                  ].map(d => (
                    <button 
                      key={d.key} 
                      className={`tab-btn ${activeDashboardTab === d.key ? 'active' : ''}`}
                      onClick={() => triggerLoaderAnimation(() => setActiveDashboardTab(d.key))}
                    >
                      {d.name}
                    </button>
                  ))}
                </div>
              </div>

              {/* Recalculation Loader Banner (non-blocking) */}
              {isDashboardLoading && (
                <div className="dashboard-comet-loader" style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  gap: '0.75rem',
                  background: 'rgba(237, 225, 204, 0.4)',
                  border: '1px solid #BC1B23',
                  borderRadius: '8px',
                  padding: '0.75rem 1.5rem',
                  marginBottom: '1.5rem',
                  color: '#BC1B23',
                  fontWeight: '700',
                  boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)'
                }}>
                  <div className="comet-spinner" style={{ width: '20px', height: '20px', border: '2px solid #BC1B23', borderTopColor: 'transparent', animation: 'rotateComet 1s linear infinite' }}></div>
                  <span>Loading / Refreshing. Please wait. Thank You</span>
                </div>
              )}

              {/* Data Period Banner */}
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '0.5rem', marginBottom: '1.5rem' }}>
                <h3 style={{ fontSize: '1.25rem', fontWeight: '700', color: '#BC1B23', margin: 0 }}>
                  {activeDashboardTab === "EXECUTIVE_DASHBOARD" && "Executive Dashboard Overview"}
                  {activeDashboardTab === "COMPANY_DASHBOARD" && `Corporate Insights: ${selectedCompany !== "All Companies" ? selectedCompany : ""}`}
                  {activeDashboardTab === "DOCTOR_DASHBOARD" && `Clinical Insights: ${selectedDoctor !== "All Doctors" ? selectedDoctor : ""}`}
                </h3>
                <span style={{ fontSize: '0.85rem', fontWeight: '600', color: '#434343', background: '#EDE1CC', padding: '0.35rem 0.75rem', borderRadius: '4px' }}>
                  Data Period: {dashboardData.kpis.dataPeriod || "Not available"}
                </span>
              </div>

              {/* Filters Toolbar Container */}
              {(() => {
                // Otherwise render the specific filters grid
                return (
                  <div style={{ background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', padding: '1.25rem', marginBottom: '2rem' }}>
                    <h4 style={{ fontSize: '0.9rem', fontWeight: '700', color: '#BC1B23', marginBottom: '1rem', borderBottom: '1px solid #EDE1CC', paddingBottom: '0.5rem' }}>
                      🔍 Filter Dashboard Metrics
                    </h4>

                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem' }}>
                      {/* Dynamic filters based on active dashboard whitelist */}
                      {(() => {
                        const mapping = {
                          "EXECUTIVE_DASHBOARD": "executive",
                          "COMPANY_DASHBOARD": "company",
                          "DOCTOR_DASHBOARD": "doctor"
                        };
                        const key = mapping[activeDashboardTab] || "executive";
                        const allowed = FILTERS_BY_DASHBOARD[key] || [];

                        return (
                          <>
                            {allowed.includes("selectedMonth") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Month</label>
                                <select value={selectedMonth} onChange={(e) => setSelectedMonth(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Months">All Months</option>
                                  {filters.months.map((m, i) => <option key={i} value={m}>{m}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedYear") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Year</label>
                                <select value={selectedYear} onChange={(e) => setSelectedYear(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Years">All Years</option>
                                  {filters.years.map((y, i) => <option key={i} value={y}>{y}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedCompany") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Company</label>
                                <select value={selectedCompany} onChange={(e) => setSelectedCompany(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Companies">All Companies</option>
                                  {filters.companies.map((c, i) => <option key={i} value={c}>{c}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedPlan") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>{activeDashboardTab === "EXECUTIVE_DASHBOARD" ? "Plan Name" : "Plan"}</label>
                                <select value={selectedPlan} onChange={(e) => setSelectedPlan(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Plans">All Plans</option>
                                  {filters.plans.map((p, i) => <option key={i} value={p}>{p}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedPlanCategory") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Plan Category</label>
                                <select value={selectedPlanCategory} onChange={(e) => setSelectedPlanCategory(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Categories">All Categories</option>
                                  {filters.planCategories.map((c, i) => <option key={i} value={c}>{c}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedDoctor") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>{activeDashboardTab === "EXECUTIVE_DASHBOARD" ? "Doctor / Trainer" : "Doctor / Expert"}</label>
                                <select value={selectedDoctor} onChange={(e) => setSelectedDoctor(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Doctors">All Doctors</option>
                                  {filters.doctors.map((d, i) => <option key={i} value={d}>{d}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedServiceCategory") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Service Category</label>
                                <select value={selectedServiceCategory} onChange={(e) => setSelectedServiceCategory(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Categories">All Categories</option>
                                  {filters.serviceCategories.map((c, i) => <option key={i} value={c}>{c}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedClinicType") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Clinic Type</label>
                                <select value={selectedClinicType} onChange={(e) => setSelectedClinicType(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Types">All Types</option>
                                  {filters.clinicTypes.map((t, i) => <option key={i} value={t}>{t}</option>)}
                                </select>
                              </div>
                            )}

                            {allowed.includes("selectedClinic") && (
                              <div className="filter-group">
                                <label style={{ fontSize: '0.75rem', fontWeight: '700', color: '#434343', display: 'block', marginBottom: '0.35rem' }}>Clinic</label>
                                <select value={selectedClinic} onChange={(e) => setSelectedClinic(e.target.value)} style={{ width: '100%', padding: '0.5rem', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '6px', color: '#434343', fontWeight: '600', cursor: 'pointer' }}>
                                  <option value="All Clinics">All Clinics</option>
                                  {filters.clinics.map((c, i) => <option key={i} value={c}>{c}</option>)}
                                </select>
                              </div>
                            )}
                          </>
                        );
                      })()}
                    </div>
                  </div>
                );
              })()}

              {/* Recalculating KPI grid cards */}
              {activeDashboardTab === "EXECUTIVE_DASHBOARD" && (
                <div style={{ marginBottom: '2.5rem' }}>
                  <h3 style={{ fontSize: '1rem', fontWeight: '700', color: '#434343', marginBottom: '1rem' }}>📈 Primary Metrics</h3>
                  <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1rem', marginBottom: '1rem' }}>
                    {(() => {
                      const primaryKpis = [
                        { label: "Eligible Members", val: dashboardData.kpis.eligibleMembers, color: "#434343", isCore: true },
                        { label: "Unique Users Activated", val: dashboardData.kpis.uniqueUsersActivated, color: "#BC1B23", isCore: true },
                        { label: "Total Activated Plans", val: dashboardData.kpis.totalActivatedPlans, color: "#BC1B23", isCore: true },
                        { label: "Engaged Members", val: dashboardData.kpis.engagedMembers, color: "#8BB2A0", isCore: true },
                        { label: "Engagement Rate", val: (Number(dashboardData.kpis.engagementRate || 0) * 100).toFixed(1) + "%", color: "#8BB2A0", isCore: true },
                        { label: "Total Sessions", val: dashboardData.kpis.totalSessions, color: "#8BB2A0", isCore: true },
                        { label: "Total Revenue", val: "₹" + Number(dashboardData.kpis.totalRevenue || 0).toLocaleString(), color: "#BC1B23", isCore: true },
                        { label: "Revenue from Offline Patients", val: "₹" + Number(dashboardData.kpis.totalRevenueFromOfflinePatients || 0).toLocaleString(), color: "#FF7F61", isCore: false },
                        { label: "Revenue from Lab Patients", val: "₹" + Number(dashboardData.kpis.totalRevenueFromLabPatients || 0).toLocaleString(), color: "#FF6875", isCore: false },
                        { label: "Total Consultation Sessions", val: dashboardData.kpis.totalConsultationSessions, color: "#434343", isCore: false },
                        { label: "Total Group Sessions", val: dashboardData.kpis.totalGroupSessions, color: "#434343", isCore: false },
                        { label: "Total Lab Sessions", val: dashboardData.kpis.totalLabSessions, color: "#434343", isCore: false },
                        { label: "Active Companies", val: dashboardData.kpis.activeCompanies, color: "#8BB2A0", isCore: false },
                        { label: "Active Clinics", val: dashboardData.kpis.activeClinics, color: "#8BB2A0", isCore: false },
                        { label: "Active Doctors / Experts", val: dashboardData.kpis.activeDoctors, color: "#8BB2A0", isCore: false }
                      ];
                      return primaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                    })()}
                  </div>

                  {/* Secondary Insights Expandable Drawer */}
                  <div style={{ marginTop: '1.5rem' }}>
                    <button 
                      onClick={() => setShowExecMore(!showExecMore)} 
                      className="btn-secondary"
                      style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', background: '#EDE1CC', border: '1px solid #EDE1CC', fontWeight: '700', padding: '0.65rem 1.25rem' }}
                    >
                      {showExecMore ? "📂 Hide Secondary Insights" : "📁 View More Insights"}
                    </button>
                    {showExecMore && (
                      <div style={{ marginTop: '1rem', padding: '1.25rem', background: 'rgba(237, 225, 204, 0.25)', border: '1px solid #EDE1CC', borderRadius: '12px' }}>
                        <h4 style={{ fontSize: '0.85rem', fontWeight: '700', color: '#434343', marginBottom: '1rem', textTransform: 'uppercase' }}>🔍 Secondary Performance Indicators</h4>
                        <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem' }}>
                          {(() => {
                            const secondaryKpis = [
                              { label: "Multiple Plan Users", val: dashboardData.kpis.multiplePlanUsers, color: "#434343", isCore: false },
                              { label: "Avg Session per Engaged Member", val: Number(dashboardData.kpis.avgSessionPerEngagedMember || 0).toFixed(2), color: "#434343", isCore: false },
                              { label: "Total Online Users", val: dashboardData.kpis.totalOnlineUsers, color: "#434343", isCore: false },
                              { label: "Total Offline Users", val: dashboardData.kpis.totalOfflineUsers, color: "#434343", isCore: false },
                              { label: "Total Group Session Users", val: dashboardData.kpis.totalGroupSessionUsers, color: "#434343", isCore: false },
                              { label: "Total Lab Users", val: dashboardData.kpis.totalLabUsers, color: "#434343", isCore: false },
                              { label: "Total Unique Consultation Users", val: dashboardData.kpis.totalUniqueConsultationUsers, color: "#434343", isCore: false },
                              { label: "Total Unique Lab Users", val: dashboardData.kpis.totalUniqueLabUsers, color: "#434343", isCore: false },
                              { label: "Total Recurring Users Offline", val: dashboardData.kpis.totalRecurringUsersOffline, color: "#434343", isCore: false },
                              { label: "Total Recurring Users Online", val: dashboardData.kpis.totalRecurringUsersOnline, color: "#434343", isCore: false },
                              { label: "Top Company Using Service", val: dashboardData.kpis.topCompanyUsingService, color: "#BC1B23", isCore: false },
                              { label: "Top Plan Sold / Used", val: dashboardData.kpis.topPlanSoldUsed, color: "#BC1B23", isCore: false },
                              { label: "Top Service Used", val: dashboardData.kpis.topServiceUsed, color: "#BC1B23", isCore: false },
                              { label: "Top Traffic Source", val: dashboardData.kpis.topTrafficSource, color: "#434343", isCore: false },
                              { label: "Top Performing Doctor", val: dashboardData.kpis.topPerformingDoctor, color: "#BC1B23", isCore: false },
                              { label: "Top Pathology Usage", val: dashboardData.kpis.topPathologyUsage, color: "#BC1B23", isCore: false },
                              { label: "COCO Users", val: dashboardData.kpis.cocoUsers, color: "#434343", isCore: false },
                              { label: "DOCO Users", val: dashboardData.kpis.docoUsers, color: "#434343", isCore: false },
                              { label: "B2B/Online Users", val: dashboardData.kpis.b2bOnlineUsers, color: "#434343", isCore: false }
                            ];
                            return secondaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                          })()}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}

              {activeDashboardTab === "COMPANY_DASHBOARD" && (
                <div style={{ marginBottom: '2.5rem' }}>
                  <h3 style={{ fontSize: '1rem', fontWeight: '700', color: '#434343', marginBottom: '1rem' }}>📈 Primary Corporate Metrics</h3>
                  <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1rem', marginBottom: '1rem' }}>
                    {(() => {
                      const primaryKpis = [
                        { label: "Eligible Members", val: dashboardData.kpis.eligibleMembers, color: "#434343", isCore: true },
                        { label: "Unique Users Activated", val: dashboardData.kpis.uniqueUsersActivated, color: "#BC1B23", isCore: true },
                        { label: "Total Activated Plans", val: dashboardData.kpis.totalActivatedPlans, color: "#BC1B23", isCore: true },
                        { label: "Engaged Members", val: dashboardData.kpis.engagedMembers, color: "#8BB2A0", isCore: true },
                        { label: "Engagement Rate", val: (Number(dashboardData.kpis.engagementRate || 0) * 100).toFixed(1) + "%", color: "#8BB2A0", isCore: true },
                        { label: "Total Sessions", val: dashboardData.kpis.totalSessions, color: "#8BB2A0", isCore: true },
                        { label: "Consultation Count", val: dashboardData.kpis.consultationCount, color: "#434343", isCore: false },
                        { label: "Group Session Count", val: dashboardData.kpis.groupSessionCount, color: "#434343", isCore: false },
                        { label: "Lab Test Count", val: dashboardData.kpis.labTestCount, color: "#434343", isCore: false },
                        { label: "Offline Visit Count", val: dashboardData.kpis.offlineVisitCount, color: "#434343", isCore: false }
                      ];
                      return primaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                    })()}
                  </div>

                  <div style={{ marginTop: '1.5rem' }}>
                    <button 
                      onClick={() => setShowExecMore(!showExecMore)} 
                      className="btn-secondary"
                      style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', background: '#EDE1CC', border: '1px solid #EDE1CC', fontWeight: '700', padding: '0.65rem 1.25rem' }}
                    >
                      {showExecMore ? "📂 Hide Secondary Insights" : "📁 View More Insights"}
                    </button>
                    {showExecMore && (
                      <div style={{ marginTop: '1rem', padding: '1.25rem', background: 'rgba(237, 225, 204, 0.25)', border: '1px solid #EDE1CC', borderRadius: '12px' }}>
                        <h4 style={{ fontSize: '0.85rem', fontWeight: '700', color: '#434343', marginBottom: '1rem', textTransform: 'uppercase' }}>🔍 Corporate Performance Indicators</h4>
                        <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem' }}>
                          {(() => {
                            const secondaryKpis = [
                              { label: "Multiple Plan Users", val: dashboardData.kpis.multiplePlanUsers, color: "#434343", isCore: false },
                              { label: "Unengaged Members", val: dashboardData.kpis.unengagedMembers, color: "#434343", isCore: false },
                              { label: "Avg Session per Engaged Member", val: Number(dashboardData.kpis.avgSessionPerEngagedMember || 0).toFixed(2), color: "#434343", isCore: false },
                              { label: "Lab Report Count", val: dashboardData.kpis.labReportCount, color: "#434343", isCore: false },
                              { label: "Active Clinics", val: dashboardData.kpis.activeClinics, color: "#434343", isCore: false },
                              { label: "Active Doctors / Experts", val: dashboardData.kpis.activeDoctors, color: "#434343", isCore: false },
                              { label: "Relationship Users", val: dashboardData.kpis.relationshipUsers, color: "#434343", isCore: false },
                              { label: "Single Plan Users", val: dashboardData.kpis.singlePlanUsers, color: "#434343", isCore: false }
                            ];
                            return secondaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                          })()}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}

              {activeDashboardTab === "DOCTOR_DASHBOARD" && (
                <div style={{ marginBottom: '2.5rem' }}>
                  <h3 style={{ fontSize: '1rem', fontWeight: '700', color: '#434343', marginBottom: '1rem' }}>📈 Primary Clinical Metrics</h3>
                  <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1rem', marginBottom: '1rem' }}>
                    {(() => {
                      const primaryKpis = [
                        { label: "Total Patients Checked", val: dashboardData.kpis.totalPatientsChecked, color: "#434343", isCore: true },
                        { label: "Unique Patients Checked", val: dashboardData.kpis.uniquePatients, color: "#BC1B23", isCore: true },
                        { label: "Total Consultation/Sessions Taken", val: dashboardData.kpis.totalConsultationSessionTaken, color: "#BC1B23", isCore: true },
                        { label: "Total Lab Test Utilization", val: dashboardData.kpis.totalLabTestUtilization, color: "#8BB2A0", isCore: true },
                        { label: "Total Revenue Earned", val: "₹" + Number(dashboardData.kpis.totalRevenue || 0).toLocaleString(), color: "#8BB2A0", isCore: true },
                        { label: "Consultations Count", val: dashboardData.kpis.consultationCount, color: "#434343", isCore: false },
                        { label: "Group Sessions Count", val: dashboardData.kpis.groupSessionCount, color: "#434343", isCore: false },
                        { label: "Lab Tests Count", val: dashboardData.kpis.labTestCount, color: "#434343", isCore: false },
                        { label: "Offline Visits Count", val: dashboardData.kpis.offlineVisitCount, color: "#434343", isCore: false }
                      ];
                      return primaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                    })()}
                  </div>

                  <div style={{ marginTop: '1.5rem' }}>
                    <button 
                      onClick={() => setShowExecMore(!showExecMore)} 
                      className="btn-secondary"
                      style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', background: '#EDE1CC', border: '1px solid #EDE1CC', fontWeight: '700', padding: '0.65rem 1.25rem' }}
                    >
                      {showExecMore ? "📂 Hide Secondary Insights" : "📁 View More Insights"}
                    </button>
                    {showExecMore && (
                      <div style={{ marginTop: '1rem', padding: '1.25rem', background: 'rgba(237, 225, 204, 0.25)', border: '1px solid #EDE1CC', borderRadius: '12px' }}>
                        <h4 style={{ fontSize: '0.85rem', fontWeight: '700', color: '#434343', marginBottom: '1rem', textTransform: 'uppercase' }}>🔍 Clinical Performance Indicators</h4>
                        <div className="validation-grid" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem' }}>
                          {(() => {
                            const secondaryKpis = [
                              { label: "Total Recurring Users", val: dashboardData.kpis.totalRecurringUsers, color: "#434343", isCore: false },
                              { label: "Average Revenue per Session", val: "₹" + Number(dashboardData.kpis.averageRevenuePerSession || 0).toFixed(2), color: "#434343", isCore: false },
                              { label: "First Service Date", val: dashboardData.kpis.firstServiceDate, color: "#434343", isCore: false },
                              { label: "Last Service Date", val: dashboardData.kpis.lastServiceDate, color: "#434343", isCore: false },
                              { label: "Top Service Category", val: dashboardData.kpis.topServiceCategory, color: "#BC1B23", isCore: false },
                              { label: "Top Company Mapped", val: dashboardData.kpis.topCompany, color: "#BC1B23", isCore: false },
                              { label: "Top Clinic Mapped", val: dashboardData.kpis.topClinic, color: "#BC1B23", isCore: false },
                              { label: "Avg Sessions per Active Month", val: Number(dashboardData.kpis.avgSessionsPerActiveMonth || 0).toFixed(2), color: "#434343", isCore: false }
                            ];
                            return secondaryKpis.map((kpi, idx) => buildKpiCard(kpi.label, kpi.val, kpi.color, kpi.isCore, idx)).filter(Boolean);
                          })()}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* Chart Grid layouts */}
              <h3 style={{ fontSize: '1rem', fontWeight: '700', color: '#434343', marginBottom: '1.25rem' }}>📊 Visual Dashboards & Trends</h3>
              
              {activeDashboardTab === "EXECUTIVE_DASHBOARD" && (
                <div className="dashboard-charts-grid">
                  {(() => {
                    const execCharts = [
                      {
                        title: "1. Top 8 Services Incurred",
                        data: dashboardData.chartTopServices,
                        type: "bar",
                        render: (chartId) => {
                          const { gradRed, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartTopServices} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Service Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Sessions" fill={`url(#${gradRed})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      {
                        title: "2. Top 5 Plans Allocated",
                        data: dashboardData.chartTopPlans,
                        type: "bar",
                        render: (chartId) => {
                          const { gradSage, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartTopPlans} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Plan Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Plans" fill={`url(#${gradSage})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Plans" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      {
                        title: "3. Top 8 Corporate Clients",
                        data: dashboardData.chartTopCompanies,
                        type: "bar",
                        render: (chartId) => {
                          const { gradCoral, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartTopCompanies} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Company Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Sessions" fill={`url(#${gradCoral})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      {
                        title: "4. COCO Clinic-wise Sessions",
                        data: dashboardData.chartCocoClinics,
                        type: "bar",
                        render: (chartId) => {
                          const { gradGray, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartCocoClinics} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Clinic Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Sessions" fill={`url(#${gradGray})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      // Secondary charts
                      ...(renderSecondaryCharts ? [
                        {
                          title: "5. DOCO Clinic-wise (Top 5)",
                          data: dashboardData.chartDocoClinics,
                          type: "bar",
                          render: (chartId) => {
                            const { gradPink, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartDocoClinics} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Clinic Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Sessions" fill={`url(#${gradPink})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "6. Top 5 Diagnostics / Lab Tests",
                          data: dashboardData.chartTopLabTests,
                          type: "bar",
                          render: (chartId) => {
                            const { gradSage, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopLabTests} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Lab Test Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Sessions" fill={`url(#${gradSage})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "7. Top Group Sessions Rendered",
                          data: dashboardData.chartTopGroupSessions,
                          type: "bar",
                          render: (chartId) => {
                            const { gradRed, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopGroupSessions} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Group Session Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Sessions" fill={`url(#${gradRed})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "8. Top 5 Doctors (by Consultation Count)",
                          data: dashboardData.chartTopDocConsults,
                          type: "bar",
                          render: (chartId) => {
                            const { gradCoral, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopDocConsults} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Doctor Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Consultations" fill={`url(#${gradCoral})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Consultations" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "9. Top Doctors by Lab Utilization",
                          data: dashboardData.chartTopDocLabs,
                          type: "bar",
                          render: (chartId) => {
                            const { gradGray, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopDocLabs} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Doctor Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Lab Tests" fill={`url(#${gradGray})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Labs Count" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "10. Overall Monthly Trend",
                          data: dashboardData.chartMonthly,
                          type: "line",
                          render: (chartId) => {
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <LineChart data={dashboardData.chartMonthly} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                                  <Line type="monotone" dataKey="Total Sessions" stroke="#BC1B23" strokeWidth={2.5} name="Total" />
                                  <Line type="monotone" dataKey="Consultation Count" stroke="#8BB2A0" strokeWidth={1.5} name="Consultations" />
                                  <Line type="monotone" dataKey="Group Session Count" stroke="#FF7F61" strokeWidth={1.5} name="Groups" />
                                </LineChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "11. Revenue Monthly Trend",
                          data: dashboardData.chartRevenueMonthly,
                          type: "line",
                          render: (chartId) => {
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <LineChart data={dashboardData.chartRevenueMonthly} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} formatter={(v) => "₹" + v.toLocaleString()} />
                                  <Line type="monotone" dataKey="Revenue" stroke="#BC1B23" strokeWidth={2.5} name="Revenue (₹)" />
                                </LineChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "12. Revenue Category Split",
                          data: dashboardData.chartRevenueCategory,
                          type: "pie",
                          render: (chartId) => {
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <PieChart>
                                  <Pie
                                    data={dashboardData.chartRevenueCategory}
                                    cx="50%"
                                    cy="45%"
                                    outerRadius={70}
                                    dataKey="Revenue"
                                    nameKey="Service Category"
                                  >
                                    {dashboardData.chartRevenueCategory.map((entry, idx) => (
                                      <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                    ))}
                                  </Pie>
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} formatter={(v) => "₹" + v.toLocaleString()} />
                                  <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                                </PieChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "13. Clinic Type Split (Sessions)",
                          data: dashboardData.chartClinicTypeSplit,
                          type: "pie",
                          render: (chartId) => {
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <PieChart>
                                  <Pie
                                    data={dashboardData.chartClinicTypeSplit}
                                    cx="50%"
                                    cy="45%"
                                    outerRadius={70}
                                    dataKey="Total Sessions"
                                    nameKey="Clinic Type"
                                  >
                                    {dashboardData.chartClinicTypeSplit.map((entry, idx) => (
                                      <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                    ))}
                                  </Pie>
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                                </PieChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "14. Patient Type Split",
                          data: dashboardData.chartPatientTypeSplit,
                          type: "pie",
                          render: (chartId) => {
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <PieChart>
                                  <Pie
                                    data={dashboardData.chartPatientTypeSplit}
                                    cx="50%"
                                    cy="45%"
                                    outerRadius={70}
                                    dataKey="Unique Users"
                                    nameKey="Patient Type"
                                  >
                                    {dashboardData.chartPatientTypeSplit.map((entry, idx) => (
                                      <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                    ))}
                                  </Pie>
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                                </PieChart>
                              </ResponsiveContainer>
                            );
                          }
                        }
                      ] : [])
                    ];

                    const visibleCharts = execCharts.map(cfg => shouldShowChart(cfg.type, cfg.data) ? cfg : null);
                    const filteredCharts = visibleCharts.filter(Boolean);

                    if (filteredCharts.length === 0) {
                      return (
                        <div style={{ gridColumn: 'span 2', padding: '3rem', textAlign: 'center', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', color: '#434343', fontWeight: 'bold' }}>
                          No chart data available for selected filters.
                        </div>
                      );
                    }

                    return filteredCharts.map((cfg, idx) => (
                      <DashboardChartCard
                        key={idx}
                        title={cfg.title}
                        data={cfg.data}
                        type={cfg.type}
                        renderChart={cfg.render}
                      />
                    ));
                  })()}
                </div>
              )}

              {activeDashboardTab === "COMPANY_DASHBOARD" && (
                <div className="company-charts-grid">
                  {(() => {
                    const compCharts = [
                      {
                        title: "1. Monthly Utilization Trends",
                        data: dashboardData.chartMonthly,
                        type: "line",
                        render: (chartId) => (
                          <ResponsiveContainer width="100%" height="85%">
                            <LineChart data={dashboardData.chartMonthly} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                              <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                              <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                              <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                              <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                              <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              <Line type="monotone" dataKey="Total Sessions" stroke="#BC1B23" strokeWidth={2.5} name="Total Sessions" />
                              <Line type="monotone" dataKey="Consultation Count" stroke="#8BB2A0" strokeWidth={1.5} name="Consultations" />
                              <Line type="monotone" dataKey="Group Session Count" stroke="#FF7F61" strokeWidth={1.5} name="Groups" />
                              <Line type="monotone" dataKey="Lab Test Count" stroke="#434343" strokeWidth={1.5} name="Labs" />
                              <Line type="monotone" dataKey="Offline Visit Count" stroke="#FF6875" strokeWidth={1.5} name="Offline Visits" />
                            </LineChart>
                          </ResponsiveContainer>
                        )
                      },
                      {
                        title: "2. Top Services",
                        data: dashboardData.chartTopServices,
                        type: "bar",
                        render: (chartId) => {
                          const { gradRed, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartTopServices} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Service Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Sessions" fill={`url(#${gradRed})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      {
                        title: "3. Plan-wise Sessions",
                        data: dashboardData.chartPlanWiseSessions,
                        type: "bar",
                        render: (chartId) => {
                          const { gradSage, shadowId } = getChartDefs(chartId);
                          return (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartPlanWiseSessions} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <defs>{renderGradients(chartId)}</defs>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Plan Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Total Sessions" fill={`url(#${gradSage})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                              </BarChart>
                            </ResponsiveContainer>
                          );
                        }
                      },
                      {
                        title: "4. Service Category Split",
                        data: dashboardData.chartCategorySplit,
                        type: "pie",
                        render: (chartId) => (
                          <ResponsiveContainer width="100%" height="85%">
                            <PieChart>
                              <Pie
                                data={dashboardData.chartCategorySplit}
                                cx="50%"
                                cy="45%"
                                outerRadius={70}
                                dataKey="Total Sessions"
                                nameKey="Service Category"
                              >
                                {dashboardData.chartCategorySplit.map((entry, idx) => (
                                  <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                ))}
                              </Pie>
                              <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                              <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                            </PieChart>
                          </ResponsiveContainer>
                        )
                      },
                      // Secondary charts
                      ...(renderSecondaryCharts ? [
                        {
                          title: "5. Engagement Funnel",
                          data: dashboardData.chartFunnel,
                          type: "bar",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <BarChart data={dashboardData.chartFunnel} margin={{ top: 15, right: 15, left: -20, bottom: 0 }}>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Funnel Stage" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Bar dataKey="Count" radius={[4, 4, 0, 0]} name="Count">
                                  {dashboardData.chartFunnel.map((entry, idx) => (
                                    <Cell key={`cell-${idx}`} fill={entry["Funnel Stage"] === "Engaged Members" ? "#8BB2A0" : "#FF7F61"} />
                                  ))}
                                </Bar>
                              </BarChart>
                            </ResponsiveContainer>
                          )
                        },
                        {
                          title: "6. Multi-Plan Overlap",
                          data: dashboardData.chartMultiPlan,
                          type: "bar",
                          render: (chartId) => {
                            const { gradRed, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartMultiPlan} layout="vertical" margin={{ top: 10, right: 30, left: 30, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis type="number" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis dataKey="Plan Combination" type="category" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} width={120} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="User Count" fill={`url(#${gradRed})`} filter={`url(#${shadowId})`} radius={[0, 4, 4, 0]} name="Users" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "7. Plan × Service Heatmap Grid",
                          data: dashboardData.chartHeatmap,
                          type: "heatmap",
                          className: "chart-card-heatmap",
                          render: (chartId) => (
                            <div className="table-preview-wrapper" style={{ maxHeight: '280px', overflowX: 'auto', overflowY: 'auto', border: '1px solid #EDE1CC', background: '#FFFDFA', borderRadius: '8px', marginTop: '0.5rem' }}>
                              <table className="preview-table" style={{ fontSize: '0.75rem', width: '100%', borderCollapse: 'collapse' }}>
                                <thead>
                                  <tr>
                                    <th style={{ background: '#EDE1CC', color: '#434343', position: 'sticky', left: 0, zIndex: 11, fontWeight: '700', padding: '8px' }}>Plan / Service</th>
                                    {[...new Set(dashboardData.chartHeatmap.map(r => r["Service Name"]))].sort().map((s, idx) => (
                                      <th key={idx} style={{ background: '#EDE1CC', color: '#434343', minWidth: '100px', fontWeight: '700', padding: '8px' }}>{s}</th>
                                    ))}
                                  </tr>
                                </thead>
                                <tbody>
                                  {[...new Set(dashboardData.chartHeatmap.map(r => r["Plan Name"]))].sort().map((plan, pIdx) => (
                                    <tr key={pIdx}>
                                      <td style={{ fontWeight: 'bold', color: '#434343', background: '#EDE1CC', position: 'sticky', left: 0, zIndex: 9, border: '1px solid #EDE1CC', padding: '8px' }}>{plan}</td>
                                      {[...new Set(dashboardData.chartHeatmap.map(r => r["Service Name"]))].sort().map((serv, sIdx) => {
                                        const item = dashboardData.chartHeatmap.find(h => h["Plan Name"] === plan && h["Service Name"] === serv);
                                        const val = item ? item["Total Sessions"] : 0;
                                        let cellBg = "#FFFDFA";
                                        if (val > 0 && val <= 5) cellBg = "#FBC2C3";
                                        else if (val > 5 && val <= 25) cellBg = "#FF7F61";
                                        else if (val > 25) cellBg = "#BC1B23";
                                        return (
                                          <td key={sIdx} style={{ background: cellBg, color: val > 25 ? '#FFFDFA' : '#434343', fontWeight: '600', textAlign: 'center', border: '1px solid #EDE1CC', padding: '8px' }}>{val}</td>
                                        );
                                      })}
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          )
                        },
                        {
                          title: "8. Relationship Chart",
                          data: dashboardData.chartRel,
                          type: "bar",
                          render: (chartId) => {
                            const { gradRed, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartRel} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Relationship Type" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Unique Users" fill={`url(#${gradRed})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Users" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "9. Revenue Trend",
                          data: dashboardData.chartRevenueMonthly,
                          type: "line",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <LineChart data={dashboardData.chartRevenueMonthly} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} formatter={(v) => "₹" + v.toLocaleString()} />
                                <Line type="monotone" dataKey="Revenue" stroke="#BC1B23" strokeWidth={2.5} name="Revenue (₹)" />
                              </LineChart>
                            </ResponsiveContainer>
                          )
                        },
                        {
                          title: "10. Clinic Type Split",
                          data: dashboardData.chartClinicTypeSplit,
                          type: "pie",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <PieChart>
                                <Pie
                                  data={dashboardData.chartClinicTypeSplit}
                                  cx="50%"
                                  cy="45%"
                                  outerRadius={70}
                                  dataKey="Total Sessions"
                                  nameKey="Clinic Type"
                                >
                                  {dashboardData.chartClinicTypeSplit.map((entry, idx) => (
                                    <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                  ))}
                                </Pie>
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              </PieChart>
                            </ResponsiveContainer>
                          )
                        },
                        {
                          title: "11. Doctor / Expert Utilization",
                          data: dashboardData.chartDocUtilization,
                          type: "bar",
                          render: (chartId) => {
                            const { gradSage, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartDocUtilization} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Doctor / Expert" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Sessions" fill={`url(#${gradSage})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Sessions" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "12. Patient Type Split",
                          data: dashboardData.chartPatientTypeSplit,
                          type: "pie",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <PieChart>
                                <Pie
                                  data={dashboardData.chartPatientTypeSplit}
                                  cx="50%"
                                  cy="45%"
                                  outerRadius={70}
                                  dataKey="Unique Users"
                                  nameKey="Patient Type"
                                >
                                  {dashboardData.chartPatientTypeSplit.map((entry, idx) => (
                                    <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                  ))}
                                </Pie>
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              </PieChart>
                            </ResponsiveContainer>
                          )
                        }
                      ] : [])
                    ];

                    const visibleCharts = compCharts.map(cfg => shouldShowChart(cfg.type, cfg.data) ? cfg : null);
                    const filteredCharts = visibleCharts.filter(Boolean);

                    if (filteredCharts.length === 0) {
                      return (
                        <div style={{ gridColumn: 'span 2', padding: '3rem', textAlign: 'center', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', color: '#434343', fontWeight: 'bold' }}>
                          No chart data available for selected filters.
                        </div>
                      );
                    }

                    return filteredCharts.map((cfg, idx) => (
                      <DashboardChartCard
                        key={idx}
                        title={cfg.title}
                        data={cfg.data}
                        type={cfg.type}
                        renderChart={cfg.render}
                        className={cfg.className || "chart-card-normal"}
                      />
                    ));
                  })()}
                </div>
              )}

              {activeDashboardTab === "DOCTOR_DASHBOARD" && (
                <div className="dashboard-charts-grid">
                  {(() => {
                    const docCharts = [
                      {
                        title: "1. Doctor Monthly Trend",
                        data: dashboardData.docMonthlyTrend,
                        type: "line",
                        render: (chartId) => (
                          <ResponsiveContainer width="100%" height="85%">
                            <LineChart data={dashboardData.docMonthlyTrend} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                              <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                              <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                              <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                              <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                              <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              <Line type="monotone" dataKey="Total Sessions" stroke="#BC1B23" strokeWidth={2.5} name="Total Sessions" />
                              <Line type="monotone" dataKey="Unique Patients" stroke="#8BB2A0" strokeWidth={1.5} name="Patients Mapped" />
                            </LineChart>
                          </ResponsiveContainer>
                        )
                      },
                      {
                        title: "2. Doctor Service Split",
                        data: dashboardData.docServiceSplit,
                        type: "pie",
                        render: (chartId) => (
                          <ResponsiveContainer width="100%" height="85%">
                            <PieChart>
                              <Pie
                                data={dashboardData.docServiceSplit}
                                cx="50%"
                                cy="45%"
                                outerRadius={70}
                                dataKey="Total Sessions"
                                nameKey="Service Category"
                              >
                                {dashboardData.docServiceSplit.map((entry, idx) => (
                                  <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                ))}
                              </Pie>
                              <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                              <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                            </PieChart>
                          </ResponsiveContainer>
                        )
                      },
                      // Secondary doctor charts (exactly 6 more, total 8)
                      ...(renderSecondaryCharts ? [
                        {
                          title: "3. Doctor Patient Type Split",
                          data: dashboardData.docPatientTypeSplit,
                          type: "pie",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <PieChart>
                                <Pie
                                  data={dashboardData.docPatientTypeSplit}
                                  cx="50%"
                                  cy="45%"
                                  outerRadius={70}
                                  dataKey="Total Sessions"
                                  nameKey="Patient Type"
                                >
                                  {dashboardData.docPatientTypeSplit.map((entry, idx) => (
                                    <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                  ))}
                                </Pie>
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              </PieChart>
                            </ResponsiveContainer>
                          )
                        },
                        {
                          title: "4. Doctor Lab Test Utilization",
                          data: dashboardData.docLabTestUtilization,
                          type: "bar",
                          render: (chartId) => {
                            const { gradSage, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.docLabTestUtilization} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Lab Test Name" stroke="#434343" style={{ fontSize: 9, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Sessions" fill={`url(#${gradSage})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Orders" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "5. Top Doctors by Consultation",
                          data: dashboardData.chartTopDocConsults,
                          type: "bar",
                          render: (chartId) => {
                            const { gradCoral, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopDocConsults} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Doctor Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Consultations" fill={`url(#${gradCoral})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Consultations" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "6. Top Doctors by Lab Utilization",
                          data: dashboardData.chartTopDocLabs,
                          type: "bar",
                          render: (chartId) => {
                            const { gradGray, shadowId } = getChartDefs(chartId);
                            return (
                              <ResponsiveContainer width="100%" height="85%">
                                <BarChart data={dashboardData.chartTopDocLabs} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                  <defs>{renderGradients(chartId)}</defs>
                                  <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                  <XAxis dataKey="Doctor Name" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                  <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                  <Bar dataKey="Total Lab Tests" fill={`url(#${gradGray})`} filter={`url(#${shadowId})`} radius={[4, 4, 0, 0]} name="Lab tests count" />
                                </BarChart>
                              </ResponsiveContainer>
                            );
                          }
                        },
                        {
                          title: "7. Doctor Revenue Trend",
                          data: dashboardData.docRevenueTrend,
                          type: "line",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <LineChart data={dashboardData.docRevenueTrend} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                                <CartesianGrid strokeDasharray="3 3" stroke="#EDE1CC" />
                                <XAxis dataKey="Month Key" stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <YAxis stroke="#434343" style={{ fontSize: 10, fontWeight: 500 }} />
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} formatter={(v) => "₹" + v.toLocaleString()} />
                                <Line type="monotone" dataKey="Revenue" stroke="#BC1B23" strokeWidth={2.5} name="Revenue (₹)" />
                              </LineChart>
                            </ResponsiveContainer>
                          )
                        },
                        {
                          title: "8. Online vs Offline Sessions Split",
                          data: dashboardData.chartOnlineOffline,
                          type: "pie",
                          render: (chartId) => (
                            <ResponsiveContainer width="100%" height="85%">
                              <PieChart>
                                <Pie
                                  data={dashboardData.chartOnlineOffline}
                                  cx="50%"
                                  cy="45%"
                                  outerRadius={70}
                                  dataKey="value"
                                  nameKey="name"
                                >
                                  {dashboardData.chartOnlineOffline.map((entry, idx) => (
                                    <Cell key={`cell-${idx}`} fill={BRAND_COLORS[idx % BRAND_COLORS.length]} />
                                  ))}
                                </Pie>
                                <Tooltip contentStyle={{ background: '#FFFDFA', border: '1px solid #EDE1CC', color: '#434343', borderRadius: '6px' }} itemStyle={{ color: '#434343' }} labelStyle={{ color: '#434343', fontWeight: 'bold' }} />
                                <Legend verticalAlign="bottom" height={45} wrapperStyle={{ fontSize: '11px', paddingTop: '10px' }} />
                              </PieChart>
                            </ResponsiveContainer>
                          )
                        }
                      ] : [])
                    ];

                    const visibleCharts = docCharts.map(cfg => shouldShowChart(cfg.type, cfg.data) ? cfg : null);
                    const filteredCharts = visibleCharts.filter(Boolean);

                    if (filteredCharts.length === 0) {
                      return (
                        <div style={{ gridColumn: 'span 2', padding: '3rem', textAlign: 'center', background: '#FFFDFA', border: '1px solid #EDE1CC', borderRadius: '12px', color: '#434343', fontWeight: 'bold' }}>
                          No chart data available for selected filters.
                        </div>
                      );
                    }

                    return filteredCharts.map((cfg, idx) => (
                      <DashboardChartCard
                        key={idx}
                        title={cfg.title}
                        data={cfg.data}
                        type={cfg.type}
                        renderChart={cfg.render}
                      />
                    ));
                  })()}
                </div>
              )}


            </>
          )}
        </section>
      )}

      {/* Tabular previews section removed */}

    </div>
  );
}
