import { useEffect, useState } from "react";
import "./App.css";

// Set VITE_API_BASE in Vercel to the deployed Render backend URL.
// Strip a trailing slash so endpoint paths are joined consistently.
const API_BASE = (
  import.meta.env.VITE_API_BASE || "http://127.0.0.1:8000"
).replace(/\/+$/, "");

function isRemovedDivision(item) {
  const value = typeof item === "object" && item !== null
    ? item.name || item.division || item.key || ""
    : item;

  const normalized = String(value ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");

  return normalized === "pcm" || normalized === "pcpm";
}

// These three are scheme/e-PMS summary fields, NOT budget categories.
// Keep them out of the Categories UI, totals, and categoryBudgets.
function isExcludedCategory(item) {
  // These are NOT budget categories. They are e-PMS/scheme summary
  // fields and must never appear in the Categories card.
  const values = [];

  if (item !== null && item !== undefined) {
    if (typeof item === "string" || typeof item === "number") {
      values.push(String(item));
    } else if (typeof item === "object") {
      // Check every useful value returned by the backend, not only `name`.
      // This protects against metadata using key/display_name/category_name
      // instead of `name`.
      Object.keys(item).forEach((key) => {
        const value = item[key];
        if (typeof value === "string" || typeof value === "number") {
          values.push(String(value));
        }
      });
    }
  }

  return values.some((value) => {
    const normalized = String(value)
      .replace(/\r|\n/g, " ")
      .replace(/[–—]/g, "-")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();

    const compact = normalized.replace(/[^a-z0-9]/g, "");

    return (
      normalized.includes("total no. of sanctions as per (e-pms)") ||
      normalized.includes("total no of sanctions as per (e-pms)") ||
      normalized.includes("total no. of sanctions as per e-pms") ||
      normalized.includes("total no of sanctions as per e-pms") ||
      normalized.includes("vetted amount as per (e-pms)") ||
      normalized.includes("vetted amount as per e-pms") ||
      normalized.includes("total no. of sanctions") ||
      normalized.includes("total no of sanctions") ||
      compact.includes("totalnoofsanctionsasperepms") ||
      compact.includes("vettedamountasperepms") ||
      compact.includes("totalnoofsanctions")
    );
  });
}


function App() {
  const [file, setFile] = useState(null);

  // E-PMS vs PFMS uses two independent raw Excel files.
  // PAY01/PAY03 continue using the existing single `file` state.
  const [epmsFile, setEpmsFile] = useState(null);
  const [pfmsFile, setPfmsFile] = useState(null);
  const [htsa03File, setHtsa03File] = useState(null);
  const [divisionWisePay01File, setDivisionWisePay01File] = useState(null);
  const [summaryEpmsFile, setSummaryEpmsFile] = useState(null);
  const [summaryPay01File, setSummaryPay01File] = useState(null);
  const [summaryPay03File, setSummaryPay03File] = useState(null);

  // Full Overview uses its own PFMS and PAY03 uploads so the
  // existing PAY01/PAY03 and E-PMS vs PFMS flows are untouched.
  const [fullOverviewEpmsFile, setFullOverviewEpmsFile] = useState(null);
  const [fullOverviewPfmsFile, setFullOverviewPfmsFile] = useState(null);
  const [fullOverviewPay03File, setFullOverviewPay03File] = useState(null);
  const [fullOverviewNqmFile, setFullOverviewNqmFile] = useState(null);
  const [fullOverviewNmicpsFile, setFullOverviewNmicpsFile] = useState(null);
  const [fullOverviewAnrfFile, setFullOverviewAnrfFile] = useState(null);
  const [fullOverviewAiFile, setFullOverviewAiFile] = useState(null);
  const [fullOverviewSerbFile, setFullOverviewSerbFile] = useState(null);
  const [fullOverviewNgmFile, setFullOverviewNgmFile] = useState(null);
  const [fullOverviewNsmFile, setFullOverviewNsmFile] = useState(null);
  const [fullOverviewRdiFile, setFullOverviewRdiFile] = useState(null);
  const [fullOverviewTdbFile, setFullOverviewTdbFile] = useState(null);

  // User-selected report period. These values are sent to the backend
  // and printed into the downloaded Excel template.
  const today = new Date().toISOString().split("T")[0];
  const currentYear = new Date().getFullYear();
  const currentFYStart = new Date().getMonth() >= 3 ? currentYear : currentYear - 1;
  const financialYearOptions = Array.from({ length: 8 }, (_, index) => {
    const startYear = currentFYStart - 3 + index;
    return `${startYear}-${String(startYear + 1).slice(-2)}`;
  });

  const [financialYear, setFinancialYear] = useState(
    `${currentFYStart}-${String(currentFYStart + 1).slice(-2)}`
  );
  const [reportDate, setReportDate] = useState(today);
  const [reportType, setReportType] = useState("PAY01");

  // PAY03-only input. Written into the downloaded PAY03 Excel report.
  const [agenciesMapped, setAgenciesMapped] = useState("");

  // Full Overview manual input.
  // This is written into the Full Overview template.
  const [fullOverviewAgenciesMapped, setFullOverviewAgenciesMapped] =
    useState("");

  const [divisions, setDivisions] = useState([]);
  const [categories, setCategories] = useState([]);

  // Scheme allocations are loaded from the backend workbook and can be
  // overridden in the browser for Full Overview report generation.
  // PAY01/PAY03 reports do not contain these scheme tables.
  const [schemes, setSchemes] = useState({
    central_sector_schemes: [],
    other_central_expenditure: [],
    central_sector_total: 0,
    other_central_total: 0,
  });
  const [schemeBudgetDraft, setSchemeBudgetDraft] = useState({
    central_sector_schemes: [],
    other_central_expenditure: [],
  });
  const [editingCentralSchemes, setEditingCentralSchemes] = useState(false);
  const [editingOtherCentral, setEditingOtherCentral] = useState(false);

  const [divisionBudgets, setDivisionBudgets] = useState({});
  const [categoryBudgets, setCategoryBudgets] = useState({});
  const [divisionBudgetDraft, setDivisionBudgetDraft] = useState({});
  const [categoryBudgetDraft, setCategoryBudgetDraft] = useState({});
  const [editingDivisionBudgets, setEditingDivisionBudgets] = useState(false);
  const [editingCategoryBudgets, setEditingCategoryBudgets] = useState(false);
  const [savingBudgetAllocation, setSavingBudgetAllocation] = useState(false);

  const [loadingMetadata, setLoadingMetadata] = useState(true);
  const [generating, setGenerating] = useState(false);

  const [generated, setGenerated] = useState(false);

  const [reportId, setReportId] = useState(null);

  const [preview, setPreview] = useState(null);
  const [showPreview, setShowPreview] = useState(false);
  const [loadingPreview, setLoadingPreview] = useState(false);

  const [message, setMessage] = useState("");
  const [error, setError] = useState("");
  const [showIfdCorrections, setShowIfdCorrections] = useState(false);
  const [ifdCorrectionRows, setIfdCorrectionRows] = useState([
    { wrong: "", corrected: "" },
  ]);
  const [savingIfdCorrections, setSavingIfdCorrections] = useState(false);
  const [ifdCorrectionMessage, setIfdCorrectionMessage] = useState("");
  const [ifdCorrectionError, setIfdCorrectionError] = useState("");

  // ============================================================
  // LOAD TEMPLATE METADATA
  // ============================================================

  useEffect(() => {
    loadMetadata();
  }, []);

  async function loadMetadata() {
    try {
      setLoadingMetadata(true);
      setError("");

      const response = await fetch(
        `${API_BASE}/template-metadata`
      );

      if (!response.ok) {
        throw new Error(
          `Unable to load template metadata. Status: ${response.status}`
        );
      }

      const data = await response.json();

      console.log("Template metadata:", data);

      const metadata = data.metadata || {};

      // --------------------------------------------------------
      // Flexible metadata handling
      // --------------------------------------------------------

      let divisionList = metadata.divisions || [];
      let categoryList = metadata.categories || [];

      // Sometimes backend may return objects instead of arrays
      if (!Array.isArray(divisionList)) {
        divisionList = Object.values(divisionList);
      }

      if (!Array.isArray(categoryList)) {
        categoryList = Object.values(categoryList);
      }

      // --------------------------------------------------------
      // Normalize divisions
      // --------------------------------------------------------

      divisionList = divisionList
        .map((item, index) => {
          if (typeof item === "string") {
            return {
              name: item,
              key: item,
              index,
            };
          }

          const displayName =
            item.name ||
            item.division ||
            item.Final_Division ||
            item.template_name ||
            `Division ${index + 1}`;

          return {
            ...item,

            // IMPORTANT:
            // Use the actual division display name as the key.
            // The backend writes the entered value into the
            // matching template division row using this name.
            name: displayName,
            key: displayName,
          };
        })
        .filter((item) => item.name)
        .filter((item) => !isRemovedDivision(item));

      // --------------------------------------------------------
      // Normalize categories
      // --------------------------------------------------------

      // IMPORTANT: The backend returns category objects such as:
      // { name, code, budget, index }.
      // Always create a stable `key` from the account code.
      // Without this key, every category can end up using the same
      // undefined state key and the automatic budget values will not
      // be displayed correctly.
      categoryList = categoryList
        .map((item, index) => {
          if (typeof item === "string") {
            const code = extractAccountCode(item);
            return {
              name: item,
              code,
              key: code || item,
              index,
              budget: "",
            };
          }

          const name =
            item.name ||
            item.category ||
            item.category_name ||
            item.display_name ||
            `Category ${index + 1}`;

          const code =
            item.code ||
            item.account_code ||
            extractAccountCode(name);

          return {
            ...item,
            name,
            code,
            // Account code is the safest unique key because the budget
            // workbook uses the account code for each category.
            key: item.key || code || name,
            index: Number.isInteger(item.index)
              ? item.index
              : index,
          };
        })
        .filter((item) => {
          const excluded = isExcludedCategory(item);
          if (excluded) {
            console.log(
              "[CATEGORY FILTER] Removed non-budget field:",
              item
            );
          }
          return !excluded;
        });

      console.log("Divisions:", divisionList);
      console.log("Categories:", categoryList);

      setDivisions(divisionList);
      setCategories(categoryList);

      // Initialize editable budget fields.
      // The current values are loaded automatically from the
      // budget workbook stored with the backend.
      const initialDivisionBudgets = {};

      divisionList.forEach((division) => {
        initialDivisionBudgets[division.key] = "";
      });

      const initialCategoryBudgets = {};

      categoryList.forEach((category) => {
        initialCategoryBudgets[category.key] = "";
      });

      setDivisionBudgets(initialDivisionBudgets);
      setCategoryBudgets(initialCategoryBudgets);

      // Final defensive cleanup: these three fields must never exist
      // in the editable category state, even after a hot reload.
      setCategoryBudgets((previous) => {
        const cleaned = { ...previous };
        Object.keys(cleaned).forEach((key) => {
          if (isExcludedCategory({ name: key })) {
            delete cleaned[key];
          }
        });
        return cleaned;
      });

      await loadDefaultBudgets(
        divisionList,
        categoryList,
        initialDivisionBudgets,
        initialCategoryBudgets
      );
    } catch (err) {
      console.error(err);

      setError(
        err.message ||
          "Unable to load division and category information."
      );
    } finally {
      setLoadingMetadata(false);
    }
  }

  // ============================================================
  // LOAD CURRENT BUDGET ALLOCATION AUTOMATICALLY
  // ============================================================

  function normalizeBudgetText(value) {
    return String(value ?? "")
      .toLowerCase()
      .replace(/\r|\n/g, " ")
      // Keep the existing UI exactly as it is, but normalize
      // the known spelling variation in the budget workbook.
      .replace(/exhibation/g, "exhibition")
      .replace(/[^a-z0-9]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function extractAccountCode(value) {
    const match = String(value ?? "").match(/\d{10,}-\d{2}/);
    return match ? match[0] : "";
  }

  function findDefaultBudget(items, target) {
    if (!Array.isArray(items)) return "";

    const targetCode = extractAccountCode(
      target?.code || target?.name || target?.key
    );

    const targetText = normalizeBudgetText(
      target?.name || target?.key || target
    );

    // ----------------------------------------------------------
    // 1. Category/account-code match.
    // This is the safest match for category allocations.
    // ----------------------------------------------------------
    if (targetCode) {
      const codeMatch = items.find(
        (item) =>
          extractAccountCode(
            item.name || item.code
          ) === targetCode
      );

      if (codeMatch) {
        return codeMatch.budget ?? "";
      }
    }

    // ----------------------------------------------------------
    // 2. Exact normalized-name match.
    // ----------------------------------------------------------
    const exact = items.find(
      (item) =>
        normalizeBudgetText(item.name) === targetText
    );

    if (exact) {
      return exact.budget ?? "";
    }

    // ----------------------------------------------------------
    // 3. Normalized-name containment match.
    // ----------------------------------------------------------
    const fuzzy = items.find((item) => {
      const text = normalizeBudgetText(item.name);

      return (
        text &&
        targetText &&
        (
          text.includes(targetText) ||
          targetText.includes(text)
        )
      );
    });

    if (fuzzy) {
      return fuzzy.budget ?? "";
    }

    // ----------------------------------------------------------
    // 4. POSITION FALLBACK.
    //
    // The supplied BE workbook and the report template contain
    // the same division rows in the same order, but some names
    // are written differently, for example:
    //
    //   S&T Capacity Building (S&TCB)  <->  S & T CB
    //   NAMD                         <->  NANO
    //
    // Do NOT hardcode those names. If a name cannot be matched,
    // use the corresponding row position from the same-format
    // workbook.
    //
    // This fallback is deliberately used only after all textual
    // and account-code matching attempts have failed.
    // ----------------------------------------------------------
    const targetIndex = Number(target?.index);

    if (
      Number.isInteger(targetIndex) &&
      targetIndex >= 0 &&
      targetIndex < items.length
    ) {
      const positionalItem = items[targetIndex];

      if (
        positionalItem &&
        positionalItem.budget !== undefined &&
        positionalItem.budget !== null
      ) {
        console.log(
          "Budget positional fallback:",
          target?.name,
          "<->",
          positionalItem.name,
          positionalItem.budget
        );

        return positionalItem.budget;
      }
    }

    return "";
  }

  async function loadDefaultBudgets(
    divisionList,
    categoryList,
    initialDivisionBudgets,
    initialCategoryBudgets
  ) {
    try {
      const response = await fetch(
        `${API_BASE}/default-budget`
      );

      const data = await response.json();

      if (!response.ok || !data.success) {
        throw new Error(
          data.detail ||
            "Unable to load the current budget allocation."
        );
      }

      const nextDivisionBudgets = {
        ...initialDivisionBudgets,
      };

      divisionList.forEach((division, index) => {
        const value = findDefaultBudget(
          data.divisions,
          {
            ...division,
            index: Number.isInteger(division.index)
              ? division.index
              : index,
          }
        );

        if (
          value !== "" &&
          value !== null &&
          value !== undefined
        ) {
          nextDivisionBudgets[
            division.key
          ] = String(value);
        }
      });

      const nextCategoryBudgets = {
        ...initialCategoryBudgets,
      };

      categoryList.forEach((category, index) => {
        // Prefer the values returned by /default-budget, which include
        // any allocation saved to the backend.
        let value = findDefaultBudget(
          data.categories,
          {
            ...category,
            index: Number.isInteger(category.index)
              ? category.index
              : index,
          }
        );

        // Fall back to the template metadata when no backend allocation
        // is available for this category.
        if (
          value === "" ||
          value === null ||
          value === undefined
        ) {
          value = category.budget;
        }

        if (
          value !== "" &&
          value !== null &&
          value !== undefined
        ) {
          nextCategoryBudgets[
            category.key
          ] = String(value);
        }
      });

      setDivisionBudgets(nextDivisionBudgets);
      setCategoryBudgets(nextCategoryBudgets);
      setDivisionBudgetDraft(nextDivisionBudgets);
      setCategoryBudgetDraft(nextCategoryBudgets);

      const sourceSchemes = data.schemes || {
        central_sector_schemes: [],
        other_central_expenditure: [],
        central_sector_total: 0,
        other_central_total: 0,
      };
      const finalSchemes = {
        ...sourceSchemes,
        central_sector_schemes: (sourceSchemes.central_sector_schemes || [])
          .map((scheme) => ({
            ...scheme,
            budget: String(scheme.budget ?? ""),
          })),
        other_central_expenditure: (sourceSchemes.other_central_expenditure || [])
          .map((scheme) => ({
            ...scheme,
            budget: String(scheme.budget ?? ""),
          })),
      };
      finalSchemes.central_sector_total = getSchemeBudgetTotal(
        finalSchemes.central_sector_schemes
      );
      finalSchemes.other_central_total = getSchemeBudgetTotal(
        finalSchemes.other_central_expenditure
      );
      setSchemes(finalSchemes);
      setSchemeBudgetDraft(finalSchemes);

      console.log(
        "Current budget allocation loaded automatically:",
        data.source_file
      );

      console.log(
        "Budget schemes loaded automatically:",
        data.schemes || {}
      );

    } catch (err) {
      console.error(
        "Automatic budget allocation loading failed:",
        err
      );

      setError(
        err.message ||
          "Unable to load the current budget allocation."
      );
    }
  }


  // ============================================================
  // FILE SELECTION
  // ============================================================

  function handleFileChange(event) {
    const selectedFile = event.target.files?.[0];

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setFile(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setFile(null);

      setError(
        "Please select an Excel file (.xlsx or .xlsm)."
      );

      return;
    }

    setFile(selectedFile);

    setMessage(
      `Selected file: ${selectedFile.name}`
    );
  }

  function handleHtsa03FileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setHtsa03File(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setHtsa03File(null);
      setError("Please select an HTSA-03 Excel file (.xlsx or .xlsm).")
      return;
    }

    setHtsa03File(selectedFile);
    setMessage(`Selected HTSA-03 file: ${selectedFile.name}`);
  }

  function handleDivisionWisePay01FileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setDivisionWisePay01File(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setDivisionWisePay01File(null);
      setError("Please select a PAY01 raw Excel file (.xlsx or .xlsm).")
      return;
    }

    setDivisionWisePay01File(selectedFile);
    setMessage(`Selected PAY01 raw file: ${selectedFile.name}`);
  }

  function handleSummaryFileChange(event, setter, label) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setter(null);
      return;
    }

    if (!/\.(xlsx|xlsm)$/i.test(selectedFile.name)) {
      setter(null);
      setError(`Please select a ${label} Excel file (.xlsx or .xlsm).`);
      return;
    }

    setter(selectedFile);
    setMessage(`Selected ${label} file: ${selectedFile.name}`);
  }

  function handleEpmsFileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setEpmsFile(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setEpmsFile(null);
      setError("Please select an e-PMS Excel file (.xlsx or .xlsm).");
      return;
    }

    setEpmsFile(selectedFile);
    setMessage(`Selected e-PMS file: ${selectedFile.name}`);
  }

  function handlePfmsFileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setPfmsFile(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setPfmsFile(null);
      setError("Please select a PFMS Excel file (.xlsx or .xlsm).");
      return;
    }

    setPfmsFile(selectedFile);
    setMessage(`Selected PFMS file: ${selectedFile.name}`);
  }

  // ============================================================
  // FULL OVERVIEW FILE SELECTION
  // ============================================================

  function handleFullOverviewEpmsFileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setFullOverviewEpmsFile(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setFullOverviewEpmsFile(null);
      setError(
        "Please select an e-PMS Excel file (.xlsx or .xlsm)."
      );
      return;
    }

    setFullOverviewEpmsFile(selectedFile);
    setMessage(
      `Selected Full Overview e-PMS file: ${selectedFile.name}`
    );
  }

  function handleFullOverviewPfmsFileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setFullOverviewPfmsFile(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setFullOverviewPfmsFile(null);
      setError(
        "Please select a PFMS Excel file (.xlsx or .xlsm)."
      );
      return;
    }

    setFullOverviewPfmsFile(selectedFile);

    setMessage(
      `Selected Full Overview PFMS file: ${selectedFile.name}`
    );
  }

  function handleFullOverviewPay03FileChange(event) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setFullOverviewPay03File(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setFullOverviewPay03File(null);
      setError(
        "Please select a PAY03 Excel file (.xlsx or .xlsm)."
      );
      return;
    }

    setFullOverviewPay03File(selectedFile);

    setMessage(
      `Selected Full Overview PAY03 file: ${selectedFile.name}`
    );
  }

  function handleFullOverviewSchemeFileChange(
    event,
    setter,
    label
  ) {
    const selectedFile = event.target.files?.[0] || null;

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");

    if (!selectedFile) {
      setter(null);
      return;
    }

    const valid =
      selectedFile.name.toLowerCase().endsWith(".xlsx") ||
      selectedFile.name.toLowerCase().endsWith(".xlsm");

    if (!valid) {
      setter(null);
      setError(
        `${label} must be an Excel file (.xlsx or .xlsm).`
      );
      return;
    }

    setter(selectedFile);
    setMessage(
      `Selected Full Overview ${label}: ${selectedFile.name}`
    );
  }

  function handleFullOverviewNqmFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewNqmFile,
      "NQM file"
    );
  }

  function handleFullOverviewNmicpsFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewNmicpsFile,
      "NMICPS file"
    );
  }

  function handleFullOverviewAnrfFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewAnrfFile,
      "ANRF file"
    );
  }

  function handleFullOverviewAiFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewAiFile,
      "AI file"
    );
  }

  function handleFullOverviewSerbFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewSerbFile,
      "SERB file"
    );
  }

  function handleFullOverviewNgmFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewNgmFile,
      "NGM file"
    );
  }

  function handleFullOverviewNsmFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewNsmFile,
      "NSM file"
    );
  }

  function handleFullOverviewRdiFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewRdiFile,
      "RDI file"
    );
  }

  function handleFullOverviewTdbFileChange(event) {
    handleFullOverviewSchemeFileChange(
      event,
      setFullOverviewTdbFile,
      "TDB file"
    );
  }

  // ============================================================
  // DIVISION BUDGET
  // ============================================================

  function handleDivisionBudgetChange(
    key,
    value
  ) {
    setDivisionBudgetDraft((previous) => ({
      ...previous,
      [key]: value,
    }));

    setGenerated(false);
    setMessage("");
    setError("");
  }

  // ============================================================
  // CATEGORY BUDGET
  // ============================================================

  function handleCategoryBudgetChange(
    key,
    value
  ) {
    setCategoryBudgetDraft((previous) => ({
      ...previous,
      [key]: value,
    }));

    setGenerated(false);
    setMessage("");
    setError("");
  }

  function getSchemeBudgetTotal(items) {
    return (items || []).reduce((total, item) => {
      const amount = parseFloat(item.budget);
      return Number.isNaN(amount) ? total : total + amount;
    }, 0);
  }

  function startSchemeBudgetEdit(section) {
    setSchemeBudgetDraft((previous) => ({
      ...previous,
      [section]:
        section === "central_sector_schemes"
          ? schemes.central_sector_schemes.map((item) => ({ ...item }))
          : schemes.other_central_expenditure.map((item) => ({ ...item })),
    }));
    if (section === "central_sector_schemes") {
      setEditingCentralSchemes(true);
    } else {
      setEditingOtherCentral(true);
    }
    setError("");
    setMessage("");
  }

  function handleSchemeBudgetChange(section, name, value) {
    setSchemeBudgetDraft((previous) => ({
      ...previous,
      [section]: previous[section].map((item) =>
        item.name === name ? { ...item, budget: value } : item
      ),
    }));
    setGenerated(false);
    setMessage("");
    setError("");
  }

  function startDivisionBudgetEdit() {
    setDivisionBudgetDraft({ ...divisionBudgets });
    setEditingDivisionBudgets(true);
    setError("");
    setMessage("");
  }

  function startCategoryBudgetEdit() {
    setCategoryBudgetDraft({ ...categoryBudgets });
    setEditingCategoryBudgets(true);
    setError("");
    setMessage("");
  }

  async function saveBudgetAllocation(section) {
    const nextDivisionBudgets =
      section === "divisions" ? divisionBudgetDraft : divisionBudgets;
    const nextCategoryBudgets =
      section === "categories" ? categoryBudgetDraft : categoryBudgets;
    const nextSchemes = {
      ...schemes,
      central_sector_schemes:
        section === "central_schemes"
          ? schemeBudgetDraft.central_sector_schemes
          : schemes.central_sector_schemes,
      other_central_expenditure:
        section === "other_central"
          ? schemeBudgetDraft.other_central_expenditure
          : schemes.other_central_expenditure,
    };
    nextSchemes.central_sector_total = getSchemeBudgetTotal(
      nextSchemes.central_sector_schemes
    );
    nextSchemes.other_central_total = getSchemeBudgetTotal(
      nextSchemes.other_central_expenditure
    );

    setSavingBudgetAllocation(true);
    try {
      const response = await fetch(`${API_BASE}/budget-allocation`, {
        method: "PUT",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          divisions: nextDivisionBudgets,
          categories: nextCategoryBudgets,
          schemes: {
            central: Object.fromEntries(
              nextSchemes.central_sector_schemes.map((item) => [
                item.name,
                item.budget,
              ])
            ),
            other: Object.fromEntries(
              nextSchemes.other_central_expenditure.map((item) => [
                item.name,
                item.budget,
              ])
            ),
          },
        }),
      });
      const data = await response.json();
      if (!response.ok || !data.success) {
        throw new Error(
          data.detail || "Unable to save the budget allocation to the backend."
        );
      }

      if (section === "divisions") {
        setDivisionBudgets(nextDivisionBudgets);
        setEditingDivisionBudgets(false);
      } else if (section === "categories") {
        setCategoryBudgets(nextCategoryBudgets);
        setEditingCategoryBudgets(false);
      } else {
        setSchemes(nextSchemes);
        setSchemeBudgetDraft(nextSchemes);
        if (section === "central_schemes") {
          setEditingCentralSchemes(false);
        } else {
          setEditingOtherCentral(false);
        }
      }

      setGenerated(false);
      setMessage("Budget allocation saved to the backend.");
      setError("");
    } catch (saveError) {
      console.error("Budget allocation could not be saved:", saveError);
      setError(
        saveError.message ||
          "Budget allocation could not be saved to the backend. Please try again."
      );
    } finally {
      setSavingBudgetAllocation(false);
    }
  }

  function updateIfdCorrectionRow(index, field, value) {
    setIfdCorrectionRows((rows) =>
      rows.map((row, rowIndex) =>
        rowIndex === index ? { ...row, [field]: value } : row
      )
    );
    setIfdCorrectionMessage("");
    setIfdCorrectionError("");
  }

  function addIfdCorrectionRow() {
    setIfdCorrectionRows((rows) => [
      ...rows,
      { wrong: "", corrected: "" },
    ]);
    setIfdCorrectionMessage("");
    setIfdCorrectionError("");
  }

  function removeIfdCorrectionRow(index) {
    setIfdCorrectionRows((rows) =>
      rows.filter((_, rowIndex) => rowIndex !== index)
    );
    setIfdCorrectionMessage("");
    setIfdCorrectionError("");
  }

  async function submitIfdCorrections(event) {
    event.preventDefault();
    setSavingIfdCorrections(true);
    setIfdCorrectionError("");
    setIfdCorrectionMessage("");

    try {
      const response = await fetch(`${API_BASE}/ifd-corrections`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          corrections: ifdCorrectionRows.map((row) => ({
            wrong: row.wrong.trim(),
            corrected: row.corrected.trim(),
          })),
        }),
      });
      const data = await response.json();
      if (!response.ok || !data.success) {
        throw new Error(
          data.detail || "Unable to save the IFD corrections."
        );
      }

      setIfdCorrectionRows([{ wrong: "", corrected: "" }]);
      setIfdCorrectionMessage(data.message);
    } catch (saveError) {
      console.error("IFD corrections could not be saved:", saveError);
      setIfdCorrectionError(
        saveError.message || "Unable to save the IFD corrections."
      );
    } finally {
      setSavingIfdCorrections(false);
    }
  }

  // ============================================================
  // TOTAL
  // ============================================================

  function getTotal(data) {
    return Object.values(data).reduce(
      (total, value) => {
        const number = parseFloat(value);

        if (Number.isNaN(number)) {
          return total;
        }

        return total + number;
      },
      0
    );
  }

  const divisionTotal = getTotal(
    divisionBudgets
  );

  // Final UI-level filter. This is deliberately separate from the metadata
  // filter so the three e-PMS fields can NEVER be rendered even if an older
  // backend response or hot-reloaded state contains them.
  const visibleCategories = categories.filter(
    (category) => !isExcludedCategory(category)
  );

  const visibleCategoryKeys = new Set(
    visibleCategories.map((category) => category.key)
  );

  const visibleCategoryBudgets = Object.fromEntries(
    Object.entries(categoryBudgets).filter(([key]) =>
      visibleCategoryKeys.has(key)
    )
  );

  const categoryTotal = getTotal(
    visibleCategoryBudgets
  );

  const difference =
    divisionTotal - categoryTotal;

  const totalsMatch =
    Math.abs(difference) < 0.01;

  // ============================================================
  // REPORT TYPE
  // ============================================================

  function handleReportTypeChange(value) {
    // Keep PAY01/PAY03 on their existing flow. E-PMS vs PFMS,
    // Full Overview, and the new division-wise HTSA-03 report use
    // completely separate upload/backend flows.
    const nextType =
      value === "PAY03"
        ? "PAY03"
        : value === "EPMS_PFMS"
          ? "EPMS_PFMS"
          : value === "FULL_OVERVIEW"
            ? "FULL_OVERVIEW"
            : value === "DIVISION_WISE_HTSA_03"
              ? "DIVISION_WISE_HTSA_03"
              : value === "SANCTION_STATUS_SUMMARY"
                ? "SANCTION_STATUS_SUMMARY"
              : "PAY01";

    setReportType(nextType);

    if (nextType !== "PAY03") {
      setAgenciesMapped("");
    }

    if (nextType !== "DIVISION_WISE_HTSA_03") {
      setHtsa03File(null);
      setDivisionWisePay01File(null);
    }

    if (nextType !== "SANCTION_STATUS_SUMMARY") {
      setSummaryEpmsFile(null);
      setSummaryPay01File(null);
      setSummaryPay03File(null);
    }

    if (nextType !== "FULL_OVERVIEW") {
      setFullOverviewEpmsFile(null);
      setFullOverviewPfmsFile(null);
      setFullOverviewPay03File(null);
      setFullOverviewNqmFile(null);
      setFullOverviewNmicpsFile(null);
      setFullOverviewAnrfFile(null);
      setFullOverviewAiFile(null);
      setFullOverviewSerbFile(null);
      setFullOverviewNgmFile(null);
      setFullOverviewNsmFile(null);
      setFullOverviewRdiFile(null);
      setFullOverviewTdbFile(null);
      setFullOverviewAgenciesMapped("");
    }

    if (nextType !== "EPMS_PFMS") {
      setEpmsFile(null);
      setPfmsFile(null);
    }

    if (
      nextType === "EPMS_PFMS" ||
      nextType === "FULL_OVERVIEW" ||
      nextType === "SANCTION_STATUS_SUMMARY"
    ) {
      setFile(null);
    }

    setGenerated(false);
    setReportId(null);
    setPreview(null);
    setShowPreview(false);
    setMessage("");
    setError("");
  }

  // ============================================================
  // GENERATE REPORT
  // ============================================================

  async function generateReport() {
    setError("");
    setMessage("");
    setGenerated(false);
    setPreview(null);
    setShowPreview(false);

    if (reportType === "SANCTION_STATUS_SUMMARY") {
      if (!summaryEpmsFile || !summaryPay01File || !summaryPay03File) {
        setError("Please upload the e-PMS, PAY01 and PAY03 raw Excel files.");
        return;
      }
      if (!financialYear) {
        setError("Please select the Financial Year.");
        return;
      }
      if (!reportDate) {
        setError("Please select the Report Date.");
        return;
      }

      const formData = new FormData();
      formData.append("epms_file", summaryEpmsFile);
      formData.append("pay01_file", summaryPay01File);
      formData.append("pay03_file", summaryPay03File);
      formData.append("financial_year", financialYear);
      formData.append("report_date", reportDate);

      try {
        setGenerating(true);
        setMessage("Generating sanction status summary... Please wait.");
        const response = await fetch(
          `${API_BASE}/generate-sanction-status-summary-report`,
          { method: "POST", body: formData }
        );
        const data = await response.json();
        if (!response.ok || !data.success) {
          throw new Error(
            data.detail || data.message || "Unable to generate the sanction status summary."
          );
        }
        setGenerated(true);
        setReportId(data.file_id);
        setPreview(data.preview || null);
        setMessage(
          `Sanction status summary generated in ${data.generation_time_seconds ?? 0} seconds.`
        );
      } catch (err) {
        console.error("Sanction status summary generation failed:", err);
        setError(err.message || "Unable to generate the sanction status summary.");
      } finally {
        setGenerating(false);
      }
      return;
    }

    // ==========================================================
    // FULL OVERVIEW — SEPARATE FLOW
    // ==========================================================
    // This branch does not use the existing PAY01/PAY03 endpoint,
    // budget validation, or existing single-file state.
    if (reportType === "DIVISION_WISE_HTSA_03") {
      if (!htsa03File || !divisionWisePay01File) {
        setError("Please upload both the HTSA-03 Excel and PAY01 raw Excel files.");
        return;
      }

      if (!financialYear) {
        setError("Please select the Financial Year.");
        return;
      }

      if (!reportDate) {
        setError("Please select the Report Date.");
        return;
      }

      const formData = new FormData();
      formData.append("pay03_file", htsa03File);
      formData.append("pay01_file", divisionWisePay01File);
      formData.append("financial_year", financialYear);
      formData.append("report_date", reportDate);

      try {
        setGenerating(true);
        setMessage("Generating Division-wise HTSA-03 report... Please wait.");

        const response = await fetch(
          `${API_BASE}/generate-division-wise-htsa-03-report`,
          {
            method: "POST",
            body: formData,
          }
        );

        const data = await response.json();

        if (!response.ok || !data.success) {
          throw new Error(
            data.detail ||
              data.message ||
              "Unable to generate the Division-wise HTSA-03 report."
          );
        }

        setGenerated(true);
        setReportId(data.file_id);
        setPreview(data.preview || null);
        setMessage(
          `Division-wise HTSA-03 report generated successfully in ${
            data.generation_time_seconds ?? 0
          } seconds.`
        );
      } catch (err) {
        console.error("Division-wise HTSA-03 generation failed:", err);
        setError(
          err.message ||
            "Unable to generate the Division-wise HTSA-03 report."
        );
      } finally {
        setGenerating(false);
      }

      return;
    }

    if (reportType === "FULL_OVERVIEW") {
      if (
        !fullOverviewEpmsFile ||
        !fullOverviewPfmsFile ||
        !fullOverviewPay03File
      ) {
        setError(
          "Please upload the e-PMS Raw, PAY01 Raw and HTSA-03 PAY03 Raw Excel files."
        );
        return;
      }

      if (!financialYear) {
        setError("Please select the Financial Year.");
        return;
      }

      if (!reportDate) {
        setError("Please select the Report Date.");
        return;
      }

      const agenciesValue = Number(
        fullOverviewAgenciesMapped
      );

      if (
        fullOverviewAgenciesMapped === "" ||
        !Number.isInteger(agenciesValue) ||
        agenciesValue < 0
      ) {
        setError(
          "Please enter a valid whole number for No. of Agencies Mapped."
        );
        return;
      }

      const formData = new FormData();

      formData.append(
        "epms_file",
        fullOverviewEpmsFile
      );

      formData.append(
        "pfms_file",
        fullOverviewPfmsFile
      );

      formData.append(
        "pay03_file",
        fullOverviewPay03File
      );

      const optionalOverviewFiles = {
        nqm_file: fullOverviewNqmFile,
        nmicps_file: fullOverviewNmicpsFile,
        anrf_file: fullOverviewAnrfFile,
        ai_file: fullOverviewAiFile,
        serb_file: fullOverviewSerbFile,
        ngm_file: fullOverviewNgmFile,
        nsm_file: fullOverviewNsmFile,
        rdi_file: fullOverviewRdiFile,
        tdb_file: fullOverviewTdbFile,
      };

      Object.entries(optionalOverviewFiles).forEach(
        ([fieldName, selectedFile]) => {
          if (selectedFile) {
            formData.append(fieldName, selectedFile);
          }
        }
      );

      formData.append(
        "financial_year",
        financialYear
      );

      formData.append(
        "report_date",
        reportDate
      );

      formData.append(
        "agencies_mapped",
        String(agenciesValue)
      );

      formData.append(
        "division_budgets",
        JSON.stringify(divisionBudgets)
      );

      formData.append(
        "scheme_budgets",
        JSON.stringify({
          central: Object.fromEntries(
            schemes.central_sector_schemes.map((scheme) => [
              scheme.name,
              scheme.budget,
            ])
          ),
          other: Object.fromEntries(
            schemes.other_central_expenditure.map((scheme) => [
              scheme.name,
              scheme.budget,
            ])
          ),
        })
      );

      try {
        setGenerating(true);

        setMessage(
          "Generating Full Overview report... Please wait."
        );

        const startTime = performance.now();

        const response = await fetch(
          `${API_BASE}/generate-full-overview-report`,
          {
            method: "POST",
            body: formData,
          }
        );

        const data = await response.json();

        const endTime = performance.now();

        const frontendTime =
          (endTime - startTime) / 1000;

        console.log(
          "Full Overview response:",
          data
        );

        if (!response.ok || !data.success) {
          throw new Error(
            data.detail ||
              data.message ||
              "Unable to generate the Full Overview report."
          );
        }

        setGenerated(true);
        setReportId(data.file_id);
        setPreview(data.preview || null);

        const backendTime =
          data.generation_time_seconds;

        if (backendTime !== undefined) {
          setMessage(
            `Full Overview report generated successfully in ${Number(
              backendTime
            ).toFixed(2)} seconds.`
          );
        } else {
          setMessage(
            `Full Overview report generated successfully in ${frontendTime.toFixed(
              2
            )} seconds.`
          );
        }
      } catch (err) {
        console.error(
          "Full Overview generation failed:",
          err
        );

        setError(
          err.message ||
            "Unable to generate the Full Overview report."
        );
      } finally {
        setGenerating(false);
      }

      return;
    }

    // ==========================================================
    // E-PMS vs PFMS — SEPARATE FLOW
    // ==========================================================
    // This branch does not use the PAY01/PAY03 endpoint, budget
    // validation, division budget inputs, or the existing file state.
    if (reportType === "EPMS_PFMS") {
      if (!epmsFile || !pfmsFile) {
        setError("Please upload both the e-PMS raw Excel and PFMS raw Excel files.");
        return;
      }

      if (!financialYear) {
        setError("Please select the Financial Year.");
        return;
      }

      if (!reportDate) {
        setError("Please select the Report Date.");
        return;
      }

      const formData = new FormData();
      formData.append("epms_file", epmsFile);
      formData.append("pfms_file", pfmsFile);
      formData.append("financial_year", financialYear);
      formData.append("report_date", reportDate);

      try {
        setGenerating(true);
        setMessage("Generating E-PMS vs PFMS report... Please wait.");

        const response = await fetch(
          `${API_BASE}/generate-epms-pfms-report`,
          {
            method: "POST",
            body: formData,
          }
        );

        const data = await response.json();

        if (!response.ok || !data.success) {
          throw new Error(
            data.detail ||
              data.message ||
              "Unable to generate the E-PMS vs PFMS report."
          );
        }

        setGenerated(true);
        setReportId(data.file_id);
        setPreview(data.preview || null);
        setMessage(
          `E-PMS vs PFMS report generated successfully in ${
            data.generation_time_seconds ?? 0
          } seconds.`
        );
      } catch (err) {
        console.error("E-PMS vs PFMS generation failed:", err);
        setError(
          err.message ||
            "Unable to generate the E-PMS vs PFMS report."
        );
      } finally {
        setGenerating(false);
      }

      return;
    }

    // ----------------------------------------------------------
    // Existing PAY01 / PAY03 flow
    // ----------------------------------------------------------
    // Do not change the existing PAY01/PAY03 processing below.

    // ----------------------------------------------------------
    // File validation
    // ----------------------------------------------------------

    if (!file) {
      setError(
        "Please upload the source Excel file first."
      );

      return;
    }

    // ----------------------------------------------------------
    // Financial Year / Report Date validation
    // ----------------------------------------------------------

    if (!financialYear) {
      setError("Please select the Financial Year.");
      return;
    }

    if (!reportDate) {
      setError("Please select the Report Date.");
      return;
    }

    // ----------------------------------------------------------
    // PAY03-only validation
    // ----------------------------------------------------------

    if (reportType === "PAY03") {
      const agenciesValue = Number(agenciesMapped);

      if (
        agenciesMapped === "" ||
        !Number.isInteger(agenciesValue) ||
        agenciesValue < 0
      ) {
        setError("Please enter a valid whole number for No. of Agencies Mapped.");
        return;
      }
    }

    // ----------------------------------------------------------
    // Budget validation
    // ----------------------------------------------------------

    if (reportType === "PAY01" && !totalsMatch) {
      setError(
        `Division and category totals are different by ${Math.abs(
          difference
        ).toFixed(2)} Cr. Please correct the values.`
      );

      return;
    }

    // ----------------------------------------------------------
    // FormData
    // ----------------------------------------------------------

    const formData = new FormData();

    formData.append(
      "file",
      file
    );

    console.log(
      "DIVISION BUDGETS SENT TO BACKEND:",
      divisionBudgets
    );

    console.log(
      "CATEGORY BUDGETS SENT TO BACKEND:",
      categoryBudgets
    );

    formData.append(
      "division_budgets",
      JSON.stringify(
        divisionBudgets
      )
    );

    formData.append(
      "category_budgets",
      JSON.stringify(
        visibleCategoryBudgets
      )
    );

    // Send the exact values selected by the user.
    // No report date or financial year is hardcoded in the backend.
    formData.append("financial_year", financialYear);
    formData.append("report_date", reportDate);
    formData.append("report_type", reportType);

    // PAY03-only input. PAY01 does not send or use this field.
    if (reportType === "PAY03") {
      formData.append("agencies_mapped", agenciesMapped);
    }

    console.log("FINANCIAL YEAR SENT TO BACKEND:", financialYear);
    console.log("REPORT DATE SENT TO BACKEND:", reportDate);

    try {
      setGenerating(true);

      setMessage(
        "Generating report... Please wait."
      );

      const startTime =
        performance.now();

      const response = await fetch(
        `${API_BASE}/generate-report`,
        {
          method: "POST",
          body: formData,
        }
      );

      const data =
        await response.json();

      const endTime =
        performance.now();

      const frontendTime =
        (endTime - startTime) / 1000;

      console.log(
        "Generate response:",
        data
      );

      // --------------------------------------------------------
      // Backend validation failure
      // --------------------------------------------------------

      if (
        data.validation_error ||
        data.success === false
      ) {
        setError(
          data.message ||
            "Division and category totals do not match."
        );

        return;
      }

      // --------------------------------------------------------
      // Backend error
      // --------------------------------------------------------

      if (!response.ok) {
        throw new Error(
          data.detail ||
            data.message ||
            "Report generation failed."
        );
      }

      // --------------------------------------------------------
      // SUCCESS
      // --------------------------------------------------------

      setGenerated(true);

      setReportId(
        data.file_id
      );

      const backendTime =
        data.generation_time_seconds;

      if (
        backendTime !== undefined
      ) {
        setMessage(
          `Report generated successfully in ${Number(
            backendTime
          ).toFixed(2)} seconds.`
        );
      } else {
        setMessage(
          `Report generated successfully in ${frontendTime.toFixed(
            2
          )} seconds.`
        );
      }
    } catch (err) {
      console.error(
        "Generate report error:",
        err
      );

      setError(
        err.message ||
          "Unable to generate report."
      );
    } finally {
      setGenerating(false);
    }
  }

  // ============================================================
  // DOWNLOAD EXCEL
  // ============================================================

  function downloadReport() {
    if (!reportId) {
      setError(
        "No generated report is available."
      );

      return;
    }

    const url =
      `${API_BASE}/download/${reportId}`;

    // The backend supplies the correct downloaded filename for the
    // selected report type (PAY01 or PAY03).
    window.open(url, "_blank");
  }

  // ============================================================
  // PREVIEW EXCEL
  // ============================================================

  async function previewReport() {
    if (!reportId) {
      setError(
        "Please generate the report first."
      );

      return;
    }

    try {
      setLoadingPreview(true);
      setError("");

      const response = await fetch(
        `${API_BASE}/preview/${reportId}`
      );

      const data =
        await response.json();

      console.log(
        "Preview response:",
        data
      );

      if (!response.ok) {
        throw new Error(
          data.detail ||
            "Unable to preview the Excel file."
        );
      }

      setPreview(data);
      setShowPreview(true);
    } catch (err) {
      console.error(
        "Preview error:",
        err
      );

      setError(
        err.message ||
          "Unable to preview Excel."
      );
    } finally {
      setLoadingPreview(false);
    }
  }

  // ============================================================
  // CLOSE PREVIEW
  // ============================================================

  function closePreview() {
    setShowPreview(false);
  }

  // ============================================================
  // RENDER
  // ============================================================

  return (
    <div className="app">

      {/* ======================================================
          HEADER
      ====================================================== */}

      <header className="page-header">

        <img
          className="header-logo header-logo-left"
          src="/dst-logo.png"
          alt="Department of Science and Technology"
        />

        <h1>
          Vigyan Dhara Scheme Budget vs Limit Assignment-
          <br />
          Summary Report Generator
        </h1>

        <img
          className="header-logo header-logo-right"
          src="/dsu-logo.png"
          alt="Data and Strategy Unit"
        />

        <button
          type="button"
          className="ifd-correction-trigger"
          onClick={() => {
            setIfdCorrectionError("");
            setIfdCorrectionMessage("");
            setShowIfdCorrections(true);
          }}
        >
          Correct IFD Numbers
        </button>

        <p>
          Upload the source Excel file and
          review the current budget allocation.
        </p>

      </header>


      {/* ======================================================
          MAIN CARD
      ====================================================== */}

      <main className="main-card">

        {/* ====================================================
            FILE UPLOAD
        ==================================================== */}

        <section className="section upload-section">

          <h2>
            2.{" "}
            {reportType === "SANCTION_STATUS_SUMMARY"
              ? "Upload e-PMS, PAY01 Release and PAY03 HTSA-03 Raw Excel Files"
              : reportType === "EPMS_PFMS"
              ? "Upload e-PMS and PFMS Raw Excel Files"
              : reportType === "FULL_OVERVIEW"
                ? "Upload PFMS and PAY03 Excel Files"
                : reportType === "DIVISION_WISE_HTSA_03"
                  ? "Upload HTSA-03 and PAY01 Raw Excel Files"
                  : "Upload Data Excel File"}
          </h2>

          {reportType === "SANCTION_STATUS_SUMMARY" ? (
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: "20px" }}>
              {[
                ["e-PMS Raw Excel", summaryEpmsFile, setSummaryEpmsFile, "e-PMS"],
                ["PAY01 Release Amount by PAO Raw Excel", summaryPay01File, setSummaryPay01File, "PAY01"],
                ["PAY03 HTSA-03 Raw Excel", summaryPay03File, setSummaryPay03File, "PAY03"],
              ].map(([label, selectedFile, setter, fileType]) => (
                <div className="upload-box" key={fileType}>
                  <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                    {label}
                  </div>
                  <input
                    type="file"
                    accept=".xlsx,.xlsm"
                    onChange={(event) => handleSummaryFileChange(event, setter, fileType)}
                  />
                  {selectedFile && (
                    <div className="selected-file">Selected: <strong>{selectedFile.name}</strong></div>
                  )}
                </div>
              ))}
            </div>
          ) : reportType === "DIVISION_WISE_HTSA_03" ? (
            <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: "20px" }}>
              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                  HTSA-03 Raw Excel
                </div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleHtsa03FileChange} />
                {htsa03File && (<div className="selected-file">Selected: <strong>{htsa03File.name}</strong></div>)}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                  PAY01 Raw Excel
                </div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleDivisionWisePay01FileChange} />
                {divisionWisePay01File && (<div className="selected-file">Selected: <strong>{divisionWisePay01File.name}</strong></div>)}
              </div>
            </div>
          ) : reportType === "EPMS_PFMS" ? (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
                gap: "20px",
              }}
            >
              <div className="upload-box">
                <div
                  style={{
                    fontWeight: "700",
                    color: "#123f73",
                    marginBottom: "10px",
                  }}
                >
                  e-PMS Raw Excel
                </div>

                <input
                  type="file"
                  accept=".xlsx,.xlsm"
                  onChange={handleEpmsFileChange}
                />

                {epmsFile && (
                  <div className="selected-file">
                    Selected:
                    <strong>{epmsFile.name}</strong>
                  </div>
                )}
              </div>

              <div className="upload-box">
                <div
                  style={{
                    fontWeight: "700",
                    color: "#123f73",
                    marginBottom: "10px",
                  }}
                >
                  PFMS Raw Excel
                </div>

                <input
                  type="file"
                  accept=".xlsx,.xlsm"
                  onChange={handlePfmsFileChange}
                />

                {pfmsFile && (
                  <div className="selected-file">
                    Selected:
                    <strong>{pfmsFile.name}</strong>
                  </div>
                )}
              </div>
            </div>
          ) : reportType === "FULL_OVERVIEW" ? (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
                gap: "20px",
              }}
            >
              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                  e-PMS Raw Excel
                  <span className="required-mark" aria-label="required">*</span>
                </div>
                <input type="file" accept=".xlsx,.xlsm" required onChange={handleFullOverviewEpmsFileChange} />
                {fullOverviewEpmsFile && (
                  <div className="selected-file">Selected: <strong>{fullOverviewEpmsFile.name}</strong></div>
                )}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                  PAY01 Raw Excel
                  <span className="required-mark" aria-label="required">*</span>
                </div>
                <input type="file" accept=".xlsx,.xlsm" required onChange={handleFullOverviewPfmsFileChange} />
                {fullOverviewPfmsFile && (
                  <div className="selected-file">Selected: <strong>{fullOverviewPfmsFile.name}</strong></div>
                )}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>
                  HTSA-03 PAY03 Raw Excel
                  <span className="required-mark" aria-label="required">*</span>
                </div>
                <input type="file" accept=".xlsx,.xlsm" required onChange={handleFullOverviewPay03FileChange} />
                {fullOverviewPay03File && (
                  <div className="selected-file">Selected: <strong>{fullOverviewPay03File.name}</strong></div>
                )}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>NQM Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewNqmFileChange} />
                {fullOverviewNqmFile && <div className="selected-file">Selected: <strong>{fullOverviewNqmFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>NMICPS Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewNmicpsFileChange} />
                {fullOverviewNmicpsFile && <div className="selected-file">Selected: <strong>{fullOverviewNmicpsFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>ANRF Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewAnrfFileChange} />
                {fullOverviewAnrfFile && <div className="selected-file">Selected: <strong>{fullOverviewAnrfFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>AI Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewAiFileChange} />
                {fullOverviewAiFile && <div className="selected-file">Selected: <strong>{fullOverviewAiFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>SERB Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewSerbFileChange} />
                {fullOverviewSerbFile && <div className="selected-file">Selected: <strong>{fullOverviewSerbFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>NGM Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewNgmFileChange} />
                {fullOverviewNgmFile && <div className="selected-file">Selected: <strong>{fullOverviewNgmFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>NSM Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewNsmFileChange} />
                {fullOverviewNsmFile && <div className="selected-file">Selected: <strong>{fullOverviewNsmFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>RDI Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewRdiFileChange} />
                {fullOverviewRdiFile && <div className="selected-file">Selected: <strong>{fullOverviewRdiFile.name}</strong></div>}
              </div>

              <div className="upload-box">
                <div style={{ fontWeight: "700", color: "#123f73", marginBottom: "10px" }}>TDB Excel</div>
                <input type="file" accept=".xlsx,.xlsm" onChange={handleFullOverviewTdbFileChange} />
                {fullOverviewTdbFile && <div className="selected-file">Selected: <strong>{fullOverviewTdbFile.name}</strong></div>}
              </div>
            </div>
          ) : (
            <>
              <div className="upload-box">
                <input
                  type="file"
                  accept=".xlsx,.xlsm"
                  onChange={handleFileChange}
                />
              </div>

              {file && (
                <div className="selected-file">
                  Selected file:
                  <strong>{file.name}</strong>
                </div>
              )}
            </>
          )}

        </section>


        {/* ====================================================
            REPORT TYPE
        ==================================================== */}

        <section className="section report-type-section">
          <h2>
            1. Select Report Type
          </h2>

          <p className="section-description">
            Select the report you want to generate.
          </p>

          <div className="budget-card" style={{ padding: "24px", marginTop: "20px" }}>
            <div className="item-name">
              <strong>Report Type</strong>
            </div>

            <select
              value={reportType}
              onChange={(event) =>
                handleReportTypeChange(event.target.value)
              }
              style={{
                width: "100%",
                marginTop: "12px",
                padding: "14px 16px",
                border: "1px solid #9bb5df",
                borderRadius: "8px",
                fontSize: "16px",
                background: "#fff",
                color: "#1f4f8f",
                boxSizing: "border-box",
              }}
            >
              <option value="PAY01">PAY01  Release Amount by PAO(PFMS)</option>
              <option value="PAY03">HTSA-03 (Division-Wise Limit Assigned,Expenditure & Balance)</option>
              <option value="DIVISION_WISE_HTSA_03">HTSA 03 (Division-wise Actual Expendtiture,DBT & Non-CNA direct payment)</option>
              <option value="EPMS_PFMS">E-PMS vs PFMS (E-PMS booking Status)</option>
              <option value="FULL_OVERVIEW">Full Overview (Division-wise Bugget Allocation vs Limit Assigned Summary Report)</option>
              <option value="SANCTION_STATUS_SUMMARY">Sanction status Summary Report (Division-wise e-PMS, PAO & CNA)</option>
            </select>
          </div>
        </section>


        {/* ====================================================
            REPORT DATE / FINANCIAL YEAR
        ==================================================== */}

        <section className="section">

          <h2>
            3. Select Financial Year and Report Date
          </h2>

          <p className="section-description">
            Select the financial year and date. These values will be printed
            in the downloaded Excel report.
          </p>

          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
              gap: "24px",
              marginTop: "20px",
            }}
          >
            <div className="budget-card" style={{ padding: "24px" }}>
              <div className="item-name">
                <strong>Financial Year</strong>
              </div>

              <select
                value={financialYear}
                onChange={(event) => {
                  setFinancialYear(event.target.value);
                  setGenerated(false);
                  setMessage("");
                  setError("");
                }}
                style={{
                  width: "100%",
                  marginTop: "12px",
                  padding: "14px 16px",
                  border: "1px solid #9bb5df",
                  borderRadius: "8px",
                  fontSize: "16px",
                  background: "#fff",
                  color: "#1f4f8f",
                  boxSizing: "border-box",
                }}
              >
                {financialYearOptions.map((year) => (
                  <option key={year} value={year}>
                    {year}
                  </option>
                ))}
              </select>
            </div>

            <div className="budget-card" style={{ padding: "24px" }}>
              <div className="item-name">
                <strong>Report Date</strong>
              </div>

              <input
                type="date"
                value={reportDate}
                onChange={(event) => {
                  setReportDate(event.target.value);
                  setGenerated(false);
                  setMessage("");
                  setError("");
                }}
                style={{
                  width: "100%",
                  marginTop: "12px",
                  padding: "13px 16px",
                  border: "1px solid #9bb5df",
                  borderRadius: "8px",
                  fontSize: "16px",
                  background: "#fff",
                  color: "#1f4f8f",
                  boxSizing: "border-box",
                }}
              />
            </div>
          </div>
        </section>


        {/* ====================================================
            LOADING METADATA
        ==================================================== */}

        {loadingMetadata && (
          <div className="loading-box">
            Loading divisions and categories...
          </div>
        )}


        {/* ====================================================
            BUDGET SECTION
        ==================================================== */}

        {(reportType === "PAY01" || reportType === "FULL_OVERVIEW") &&
          !loadingMetadata &&
          divisions.length > 0 &&
          categories.length > 0 && (

          <section className="section">

            <div className="section-header">
              <h2>
                3. Enter Total Budget Allocation
              </h2>

              <span className="section-header-date">
                As per Updated OM Dated on 09.09.2026
              </span>
            </div>

            <p className="section-description">
              Enter the budget amount in Cr. for
              each division and category.
            </p>


            <div className="budget-grid">

              {/* ==============================================
                  DIVISIONS
              ============================================== */}

              <div className="budget-card">

                <div className="card-header">

                  <h3>
                    Divisions
                  </h3>

                  <span className="total-budget-summary">
                    <span className="total-budget-amount">
                      Total:{" "}
                      {getTotal(
                        editingDivisionBudgets
                          ? divisionBudgetDraft
                          : divisionBudgets
                      ).toFixed(2)}
                      {" "}Cr
                    </span>
                  </span>
                  <button
                    type="button"
                    className="budget-edit-button"
                    disabled={savingBudgetAllocation}
                    onClick={() =>
                      editingDivisionBudgets
                        ? saveBudgetAllocation("divisions")
                        : startDivisionBudgetEdit()
                    }
                  >
                    {editingDivisionBudgets ? "Save" : "Edit"}
                  </button>

                </div>


                <div className="items-container">

                  {divisions.map(
                    (division, index) => (

                    <div
                      className="budget-row"
                      key={
                        division.key ||
                        index
                      }
                    >

                      <div className="item-name">

                        <strong>
                          {division.name}
                        </strong>

                        {division.code && (
                          <small>
                            {division.code}
                          </small>
                        )}

                      </div>


                      <div className="input-wrapper">

                        <input
                          type="number"
                          min="0"
                          step="0.01"
                          placeholder="Enter amount"
                          value={
                            (editingDivisionBudgets
                              ? divisionBudgetDraft
                              : divisionBudgets)[
                              division.key
                            ] ?? ""
                          }
                          disabled={
                            !editingDivisionBudgets || savingBudgetAllocation
                          }
                          onChange={(event) =>
                            handleDivisionBudgetChange(
                              division.key,
                              event.target.value
                            )
                          }
                        />

                        <span>
                          Cr
                        </span>

                      </div>

                    </div>

                  ))}

                </div>

              </div>


              {/* ==============================================
                  CATEGORIES
              ============================================== */}

              <div className="budget-card">

                <div className="card-header">

                  <h3>
                    Categories
                  </h3>

                  <span className="total-budget-summary">
                    <span className="total-budget-amount">
                      Total:{" "}
                      {getTotal(
                        editingCategoryBudgets
                          ? categoryBudgetDraft
                          : visibleCategoryBudgets
                      ).toFixed(2)}
                      {" "}Cr
                    </span>
                  </span>
                  <button
                    type="button"
                    className="budget-edit-button"
                    disabled={savingBudgetAllocation}
                    onClick={() =>
                      editingCategoryBudgets
                        ? saveBudgetAllocation("categories")
                        : startCategoryBudgetEdit()
                    }
                  >
                    {editingCategoryBudgets ? "Save" : "Edit"}
                  </button>

                </div>


                <div className="items-container">

                  {visibleCategories.map(
                    (category, index) => (

                    <div
                      className="budget-row"
                      key={
                        category.key ||
                        index
                      }
                    >

                      <div className="item-name">

                        <strong>
                          {category.name}
                        </strong>

                        {category.code && (
                          <small>
                            {category.code}
                          </small>
                        )}

                      </div>


                      <div className="input-wrapper">

                        <input
                          type="number"
                          min="0"
                          step="0.01"
                          placeholder="Enter amount"
                          value={
                            (editingCategoryBudgets
                              ? categoryBudgetDraft
                              : categoryBudgets)[
                              category.key
                            ] ?? ""
                          }
                          disabled={
                            !editingCategoryBudgets || savingBudgetAllocation
                          }
                          onChange={(event) =>
                            handleCategoryBudgetChange(
                              category.key,
                              event.target.value
                            )
                          }
                        />

                        <span>
                          Cr
                        </span>

                      </div>

                    </div>

                  ))}

                </div>

              </div>

            </div>


            {/* ==================================================
                SCHEMES FROM BUDGET WORKBOOK
                --------------------------------------------------
                These values are included in Full Overview reports.
                They do not affect PAY01/PAY03 reports.
            ================================================== */}

            {(
              schemes.central_sector_schemes?.length > 0 ||
              schemes.other_central_expenditure?.length > 0
            ) && (
              <div
                className="budget-grid"
                style={{ marginTop: "24px" }}
              >
                <div className="budget-card">
                  <div className="card-header">
                    <h3>Central Sector Schemes</h3>
                    <span className="total-budget-summary">
                      <span className="total-budget-amount">
                        Total:{" "}
                        {getSchemeBudgetTotal(
                          editingCentralSchemes
                            ? schemeBudgetDraft.central_sector_schemes
                            : schemes.central_sector_schemes
                        ).toFixed(2)}{" "}
                        Cr
                      </span>
                    </span>
                    <button
                      type="button"
                      className="budget-edit-button"
                      disabled={savingBudgetAllocation}
                      onClick={() =>
                        editingCentralSchemes
                          ? saveBudgetAllocation("central_schemes")
                          : startSchemeBudgetEdit("central_sector_schemes")
                      }
                    >
                      {editingCentralSchemes ? "Save" : "Edit"}
                    </button>
                  </div>

                  <div className="items-container">
                    {(schemes.central_sector_schemes || []).map(
                      (scheme, index) => (
                        <div
                          className="budget-row"
                          key={`central-${scheme.name}-${index}`}
                        >
                          <div className="item-name">
                            <strong>{scheme.name}</strong>
                          </div>

                          <div className="input-wrapper">
                            <input
                              type="number"
                              min="0"
                              step="0.01"
                              value={
                                editingCentralSchemes
                                  ? schemeBudgetDraft.central_sector_schemes.find(
                                      (item) => item.name === scheme.name
                                    )?.budget ?? ""
                                  : Number(scheme.budget || 0).toFixed(2)
                              }
                              disabled={
                                !editingCentralSchemes || savingBudgetAllocation
                              }
                              onChange={(event) =>
                                handleSchemeBudgetChange(
                                  "central_sector_schemes",
                                  scheme.name,
                                  event.target.value
                                )
                              }
                              aria-label={`${scheme.name} budget`}
                            />
                            <span>Cr</span>
                          </div>
                        </div>
                      )
                    )}
                  </div>
                </div>

                <div className="budget-card">
                  <div className="card-header">
                    <h3>Other Central Expenditure</h3>
                    <span className="total-budget-summary">
                      <span className="total-budget-amount">
                        Total:{" "}
                        {getSchemeBudgetTotal(
                          editingOtherCentral
                            ? schemeBudgetDraft.other_central_expenditure
                            : schemes.other_central_expenditure
                        ).toFixed(2)}{" "}
                        Cr
                      </span>
                    </span>
                    <button
                      type="button"
                      className="budget-edit-button"
                      disabled={savingBudgetAllocation}
                      onClick={() =>
                        editingOtherCentral
                          ? saveBudgetAllocation("other_central")
                          : startSchemeBudgetEdit("other_central_expenditure")
                      }
                    >
                      {editingOtherCentral ? "Save" : "Edit"}
                    </button>
                  </div>

                  <div className="items-container">
                    {(schemes.other_central_expenditure || []).map(
                      (scheme, index) => (
                        <div
                          className="budget-row"
                          key={`other-central-${scheme.name}-${index}`}
                        >
                          <div className="item-name">
                            <strong>{scheme.name}</strong>
                          </div>

                          <div className="input-wrapper">
                            <input
                              type="number"
                              min="0"
                              step="0.01"
                              value={
                                editingOtherCentral
                                  ? schemeBudgetDraft.other_central_expenditure.find(
                                      (item) => item.name === scheme.name
                                    )?.budget ?? ""
                                  : Number(scheme.budget || 0).toFixed(2)
                              }
                              disabled={
                                !editingOtherCentral || savingBudgetAllocation
                              }
                              onChange={(event) =>
                                handleSchemeBudgetChange(
                                  "other_central_expenditure",
                                  scheme.name,
                                  event.target.value
                                )
                              }
                              aria-label={`${scheme.name} budget`}
                            />
                            <span>Cr</span>
                          </div>
                        </div>
                      )
                    )}
                  </div>
                </div>
              </div>
            )}


            {/* ==================================================
                VALIDATION
            ================================================== */}

            <div
              className={
                totalsMatch
                  ? "validation-box success"
                  : "validation-box error"
              }
            >

              <div>
                <strong>
                  Total Division Budget:
                </strong>

                {" "}

                {divisionTotal.toFixed(2)}
                {" "}Cr
              </div>


              <div>
                <strong>
                  Total Category Budget:
                </strong>

                {" "}

                {categoryTotal.toFixed(2)}
                {" "}Cr
              </div>


              <div>
                <strong>
                  Difference:
                </strong>

                {" "}

                {difference.toFixed(2)}
                {" "}Cr
              </div>


              <div className="validation-message">

                {totalsMatch ? (
                  <>
                    ✓ Division and category
                    totals match.
                  </>
                ) : (
                  <>
                    ⚠ Division and category
                    totals are different.
                    Please check the entered
                    values.
                  </>
                )}

              </div>

            </div>


          </section>

        )}


        {reportType === "SANCTION_STATUS_SUMMARY" && (
          <section
            className="section"
            style={{ width: "100%", boxSizing: "border-box", marginTop: "20px" }}
          >
            {error && <div className="message-box error-message">{error}</div>}
            {message && <div className="message-box success-message">✓ {message}</div>}
            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !summaryEpmsFile ||
                !summaryPay01File ||
                !summaryPay03File
              }
              style={{ width: "100%", boxSizing: "border-box", marginTop: "4px" }}
            >
              {generating
                ? "Generating Sanction Status Summary..."
                : "Generate Sanction Status Summary Report"}
            </button>

            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                >
                  {loadingPreview ? "Loading Preview..." : "Preview Excel"}
                </button>
                <button className="download-button" onClick={downloadReport}>
                  Download Filled Excel
                </button>
              </div>
            )}
          </section>
        )}

        {/* ====================================================
            PAY01 GENERATE SECTION
            --------------------------------------------------
            Generate button for PAY01 report after budget
            validation section.
        ==================================================== */}

        {reportType === "PAY01" && !loadingMetadata && (
          <section
            className="section"
            style={{
              width: "100%",
              boxSizing: "border-box",
              marginTop: "20px",
            }}
          >
            {error && (
              <div
                className="message-box error-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                {error}
              </div>
            )}

            {message && (
              <div
                className="message-box success-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                ✓ {message}
              </div>
            )}

            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !file ||
                !totalsMatch
              }
              style={{
                width: "100%",
                boxSizing: "border-box",
                marginTop: "4px",
              }}
            >
              {generating
                ? "Generating PAY01 Report..."
                : "Generate PAY01 Report"}
            </button>

            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                >
                  {loadingPreview
                    ? "Loading Preview..."
                    : "Preview Excel"}
                </button>

                <button
                  className="download-button"
                  onClick={downloadReport}
                >
                  Download Filled Excel
                </button>
              </div>
            )}
          </section>
        )}


        {/* ====================================================
            E-PMS VS PFMS GENERATE SECTION
            ----------------------------------------------------
            This is deliberately outside the PAY01 section.
            Therefore E-PMS vs PFMS gets its own Generate button
            while PAY01 and PAY03 continue using their own flows.
        ==================================================== */}

        {reportType === "EPMS_PFMS" && (
          <section
            className="section"
            style={{
              width: "100%",
              boxSizing: "border-box",
              marginTop: "20px",
            }}
          >
            {error && (
              <div
                className="message-box error-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                {error}
              </div>
            )}

            {message && (
              <div
                className="message-box success-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                ✓ {message}
              </div>
            )}

            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !epmsFile ||
                !pfmsFile
              }
              style={{
                width: "100%",
                boxSizing: "border-box",
                marginTop: "4px",
              }}
            >
              {generating
                ? "Generating E-PMS vs PFMS Report..."
                : "Generate E-PMS vs PFMS Report"}
            </button>

            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                >
                  {loadingPreview
                    ? "Loading Preview..."
                    : "Preview Excel"}
                </button>

                <button
                  className="download-button"
                  onClick={downloadReport}
                >
                  Download Filled Excel
                </button>
              </div>
            )}
          </section>
        )}


        {reportType === "DIVISION_WISE_HTSA_03" && (
          <section
            className="section"
            style={{
              width: "100%",
              boxSizing: "border-box",
              marginTop: "20px",
            }}
          >
            {error && (
              <div
                className="message-box error-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                {error}
              </div>
            )}

            {message && (
              <div
                className="message-box success-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginBottom: "16px",
                }}
              >
                ✓ {message}
              </div>
            )}

            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !htsa03File ||
                !divisionWisePay01File
              }
              style={{
                width: "100%",
                boxSizing: "border-box",
                marginTop: "4px",
              }}
            >
              {generating
                ? "Generating Division-wise HTSA-03 Report..."
                : "Generate Division-wise HTSA-03 Report"}
            </button>

            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                >
                  {loadingPreview
                    ? "Loading Preview..."
                    : "Preview Excel"}
                </button>

                <button
                  className="download-button"
                  onClick={downloadReport}
                >
                  Download Filled Excel
                </button>
              </div>
            )}
          </section>
        )}

        {reportType === "FULL_OVERVIEW" && (
          <section
            className="section"
            style={{
              width: "100%",
              boxSizing: "border-box",
              marginTop: "20px",
            }}
          >
            <div
              className="budget-card"
              style={{
                width: "100%",
                boxSizing: "border-box",
                padding: "22px 24px",
                margin: 0,
              }}
            >
              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "260px 1fr",
                  alignItems: "center",
                  columnGap: "24px",
                  marginBottom: "16px",
                }}
              >
                <div
                  style={{
                    fontSize: "16px",
                    fontWeight: "700",
                    color: "#123f73",
                    textAlign: "left",
                    whiteSpace: "nowrap",
                  }}
                >
                  No. of Agencies Mapped
                </div>

                <div
                  style={{
                    fontSize: "16px",
                    color: "#5579a8",
                    textAlign: "center",
                    lineHeight: "1.5",
                  }}
                >
                  Enter the number of agencies mapped. This value will be
                  printed in the Full Overview Excel report.
                </div>
              </div>

              <input
                type="number"
                min="0"
                step="1"
                value={fullOverviewAgenciesMapped}
                onChange={(event) => {
                  setFullOverviewAgenciesMapped(
                    event.target.value
                  );
                  setGenerated(false);
                  setReportId(null);
                  setPreview(null);
                  setShowPreview(false);
                  setMessage("");
                  setError("");
                }}
                placeholder="Enter number of agencies mapped"
                style={{
                  display: "block",
                  width: "100%",
                  height: "44px",
                  padding: "10px 14px",
                  margin: 0,
                  boxSizing: "border-box",
                  border: "1px solid #9bb5df",
                  borderRadius: "7px",
                  fontSize: "16px",
                  fontFamily: "inherit",
                  background: "#ffffff",
                  color: "#1f4f8f",
                  outline: "none",
                }}
              />
            </div>

            {error && (
              <div
                className="message-box error-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginTop: "16px",
                }}
              >
                {error}
              </div>
            )}

            {message && (
              <div
                className="message-box success-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginTop: "16px",
                }}
              >
                ✓ {message}
              </div>
            )}

            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !fullOverviewEpmsFile ||
                !fullOverviewPfmsFile ||
                !fullOverviewPay03File ||
                fullOverviewAgenciesMapped === "" ||
                !Number.isInteger(
                  Number(fullOverviewAgenciesMapped)
                ) ||
                Number(fullOverviewAgenciesMapped) < 0
              }
              style={{
                width: "100%",
                marginTop: "20px",
                boxSizing: "border-box",
              }}
            >
              {generating
                ? "Generating Full Overview Report..."
                : "Generate Full Overview Report"}
            </button>

            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                  style={{
                    width: "100%",
                    minHeight: "48px",
                    boxSizing: "border-box",
                  }}
                >
                  {loadingPreview
                    ? "Loading Preview..."
                    : "Preview Excel"}
                </button>

                <button
                  className="download-button"
                  onClick={downloadReport}
                  style={{
                    width: "100%",
                    minHeight: "48px",
                    boxSizing: "border-box",
                  }}
                >
                  Download Filled Full Overview Excel
                </button>
              </div>
            )}
          </section>
        )}

        {reportType === "PAY03" && (
          <section
            className="section"
            style={{
              width: "100%",
              boxSizing: "border-box",
              marginTop: "20px",
            }}
          >
            {/* ==================================================
                PAY03 - NO. OF AGENCIES MAPPED
            ================================================== */}
            <div
              className="budget-card"
              style={{
                width: "100%",
                boxSizing: "border-box",
                padding: "22px 24px",
                margin: 0,
              }}
            >
              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "260px 1fr",
                  alignItems: "center",
                  columnGap: "24px",
                  marginBottom: "16px",
                }}
              >
                <div
                  style={{
                    fontSize: "16px",
                    fontWeight: "700",
                    color: "#123f73",
                    textAlign: "left",
                    whiteSpace: "nowrap",
                  }}
                >
                  No. of Agencies Mapped
                </div>

                <div
                  style={{
                    fontSize: "16px",
                    color: "#5579a8",
                    textAlign: "center",
                    lineHeight: "1.5",
                  }}
                >
                  Enter the number of agencies mapped. This value will be printed
                  in the downloaded PAY03 Excel report.
                </div>
              </div>

              <input
                type="number"
                min="0"
                step="1"
                value={agenciesMapped}
                onChange={(event) => {
                  setAgenciesMapped(event.target.value);
                  setGenerated(false);
                  setReportId(null);
                  setPreview(null);
                  setShowPreview(false);
                  setMessage("");
                  setError("");
                }}
                placeholder="Enter number of agencies mapped"
                style={{
                  display: "block",
                  width: "100%",
                  height: "44px",
                  padding: "10px 14px",
                  margin: 0,
                  boxSizing: "border-box",
                  border: "1px solid #9bb5df",
                  borderRadius: "7px",
                  fontSize: "16px",
                  fontFamily: "inherit",
                  background: "#ffffff",
                  color: "#1f4f8f",
                  outline: "none",
                }}
              />
            </div>

            {/* ==================================================
                PAY03 - MESSAGES
            ================================================== */}
            {error && (
              <div
                className="message-box error-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginTop: "16px",
                }}
              >
                {error}
              </div>
            )}

            {message && (
              <div
                className="message-box success-message"
                style={{
                  width: "100%",
                  boxSizing: "border-box",
                  marginTop: "16px",
                }}
              >
                ✓ {message}
              </div>
            )}

            {/* ==================================================
                PAY03 - GENERATE
            ================================================== */}
            <button
              className="generate-button"
              onClick={generateReport}
              disabled={
                generating ||
                !file ||
                agenciesMapped === "" ||
                !Number.isInteger(Number(agenciesMapped)) ||
                Number(agenciesMapped) < 0
              }
              style={{
                width: "100%",
                marginTop: "20px",
                boxSizing: "border-box",
              }}
            >
              {generating
                ? "Generating PAY03 Report..."
                : "Generate PAY03 Report"}
            </button>

            {/* ==================================================
                PAY03 - PREVIEW / DOWNLOAD
            ================================================== */}
            {generated && reportId && (
              <div
                className="report-actions"
                style={{
                  width: "100%",
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "18px",
                  marginTop: "18px",
                  boxSizing: "border-box",
                }}
              >
                <button
                  className="preview-button"
                  onClick={previewReport}
                  disabled={loadingPreview}
                  style={{
                    width: "100%",
                    minHeight: "48px",
                    boxSizing: "border-box",
                  }}
                >
                  {loadingPreview
                    ? "Loading Preview..."
                    : "Preview Excel"}
                </button>

                <button
                  className="download-button"
                  onClick={downloadReport}
                  style={{
                    width: "100%",
                    minHeight: "48px",
                    boxSizing: "border-box",
                  }}
                >
                  Download Filled PAY03 Excel
                </button>
              </div>
            )}
          </section>
        )}
      </main>




      {/* ======================================================
          EXCEL PREVIEW
      ====================================================== */}

      {showPreview &&
        preview && (

        <div className="preview-overlay">

          <div className="preview-modal">

            <div className="preview-header">

              <div>

                <h2>
                  Excel Preview
                </h2>

                <p>
                  Sheet:{" "}
                  <strong>
                    {preview.sheet_name}
                  </strong>
                </p>

              </div>


              <button
                className="close-button"
                onClick={
                  closePreview
                }
              >
                ×
              </button>

            </div>


            <div className="preview-info">

              Rows:
              {" "}
              {preview.total_rows}

              {" "} | {" "}

              Columns:
              {" "}
              {preview.total_columns}

            </div>


            <div className="excel-preview">

              <table>

                <tbody>

                  {preview.rows.map(
                    (row, rowIndex) => (

                    <tr
                      key={rowIndex}
                    >

                      {row.map(
                        (cell, cellIndex) => (

                        <td
                          key={
                            cellIndex
                          }
                        >
                          {cell}
                        </td>

                        ))}

                    </tr>

                  ))}

                </tbody>

              </table>

            </div>


            <div className="preview-footer">

              <button
                className="download-button"
                onClick={
                  downloadReport
                }
              >
                Download Filled Excel
              </button>

              <button
                className="close-preview-button"
                onClick={
                  closePreview
                }
              >
                Close Preview
              </button>

            </div>

          </div>

        </div>

      )}

      {showIfdCorrections && (
        <div className="preview-overlay">
          <section
            className="ifd-correction-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="ifd-correction-title"
          >
            <div className="preview-header">
              <div>
                <h2 id="ifd-correction-title">Correct IFD Numbers</h2>
                <p>
                  Entries are used for report corrections. If the workbook is
                  open, they are saved in the application fallback store.
                </p>
              </div>
              <button
                type="button"
                className="close-button"
                aria-label="Close IFD correction form"
                onClick={() => setShowIfdCorrections(false)}
              >
                ×
              </button>
            </div>

            <form className="ifd-correction-form" onSubmit={submitIfdCorrections}>
              {ifdCorrectionMessage && (
                <div className="message-box success-message" role="status">
                  {ifdCorrectionMessage}
                </div>
              )}
              {ifdCorrectionError && (
                <div className="message-box error-message" role="alert">
                  {ifdCorrectionError}
                </div>
              )}

              <div className="ifd-correction-rows">
                {ifdCorrectionRows.map((row, index) => (
                  <div className="ifd-correction-row" key={index}>
                    <label>
                      <span>Wrong IFD Number</span>
                      <input
                        type="text"
                        value={row.wrong}
                        onChange={(event) =>
                          updateIfdCorrectionRow(index, "wrong", event.target.value)
                        }
                        placeholder="Enter wrong IFD number"
                        required
                      />
                    </label>
                    <label>
                      <span>Corrected IFD Number</span>
                      <input
                        type="text"
                        value={row.corrected}
                        onChange={(event) =>
                          updateIfdCorrectionRow(index, "corrected", event.target.value)
                        }
                        placeholder="Enter corrected IFD number"
                        required
                      />
                    </label>
                    {ifdCorrectionRows.length > 1 && (
                      <button
                        type="button"
                        className="ifd-correction-remove"
                        onClick={() => removeIfdCorrectionRow(index)}
                        aria-label={`Remove IFD correction row ${index + 1}`}
                      >
                        Remove
                      </button>
                    )}
                  </div>
                ))}
              </div>

              <button
                type="button"
                className="ifd-correction-add"
                onClick={addIfdCorrectionRow}
              >
                + Add another IFD number
              </button>

              <div className="preview-footer">
                <button
                  type="button"
                  className="close-preview-button"
                  onClick={() => setShowIfdCorrections(false)}
                  disabled={savingIfdCorrections}
                >
                  Close
                </button>
                <button
                  type="submit"
                  className="download-button"
                  disabled={savingIfdCorrections}
                >
                  {savingIfdCorrections ? "Saving..." : "Submit Corrections"}
                </button>
              </div>
            </form>
          </section>
        </div>
      )}

      <footer className="site-footer">
        <span>Department of Science &amp; Technology</span>
        <span className="site-footer-separator">|</span>
        <span>Data &amp; Strategy Unit</span>
      </footer>

    </div>
  );
}

export default App;
