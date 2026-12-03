"use client";

import { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { BarcodeLabel } from "@/components/BarcodeLabel";
import { CompanyPrintFooter, CompanyPrintHeader } from "@/components/CompanyPrintBranding";
import { EMPTY_COMPANY_PROFILE, normalizeCompanyProfile, type CompanyProfileData } from "@/lib/company-profile";
import {
  Plus,
  Printer,
  Search,
  ArrowRightLeft,
  AlertTriangle,
  Upload,
  FileSpreadsheet,
  FolderTree,
  FolderOpen,
  Image as ImageIcon,
  Download,
  X,
  CheckCircle2,
  Pencil,
  ChevronLeft,
  ChevronRight,
} from "lucide-react";

interface AssetItem {
  id: string;
  orderNumber: number | null;
  barcode: string;
  barcodeSource: "PREDEFINED" | "GENERATED";
  codificationCode: string | null;
  imageUrl: string | null;
  name: string;
  brand: string | null;
  model: string | null;
  serialNumber: string | null;
  status: string;
  purchaseDate: string;
  purchasePrice: number;
  accountingAccount: string | null;
  invoiceNumber: string | null;
  category: { id: string; name: string; code: string };
  location: { id: string; code: string; name: string } | null;
  supplier: { id: string; name: string } | null;
  depreciation: {
    netBookValue: number;
    depreciationProgressPercent: number;
    recommendReform: boolean;
    reformReasons: string[];
  } | null;
}

interface CategoryOption {
  id: string;
  name: string;
  code: string;
  family?: string;
  _count?: { assets: number };
}

interface RefOption {
  id: string;
  name: string;
  code?: string;
}

interface AssignmentHistoryEntry {
  id: string;
  decisionNumber: string | null;
  reason: string | null;
  assignedAt: string;
  fromLocation: { code: string; name: string } | null;
  toLocation: { code: string; name: string } | null;
  assignedBy: { name: string };
}

function getSuggestedAccountingAccount(categoryCode?: string): string | null {
  if (["BUR", "CHA", "ARM", "MOB"].includes(categoryCode ?? "")) return "21841";
  if (["LAP", "PC", "IMP", "INF"].includes(categoryCode ?? "")) return "21832";
  if (["TEL", "RES"].includes(categoryCode ?? "")) return "21834";
  if (categoryCode === "ELE") return "21838";
  return null;
}

export default function AssetsPage() {
  const [assets, setAssets] = useState<AssetItem[]>([]);
  const [categories, setCategories] = useState<CategoryOption[]>([]);
  const [locations, setLocations] = useState<RefOption[]>([]);
  const [suppliers, setSuppliers] = useState<RefOption[]>([]);
  const [companyProfile, setCompanyProfile] = useState<CompanyProfileData>(EMPTY_COMPANY_PROFILE);

  const [search, setSearch] = useState("");
  const [selectedFamily, setSelectedFamily] = useState<string>("");
  const [selectedCategoryId, setSelectedCategoryId] = useState<string>("");
  const [formFamily, setFormFamily] = useState<string>("");
  const [editFamily, setEditFamily] = useState<string>("");
  const [selectedLocationId, setSelectedLocationId] = useState<string>("");
  const [selectedAssetId, setSelectedAssetId] = useState<string | null>(null);
  const [assignmentHistory, setAssignmentHistory] = useState<AssignmentHistoryEntry[]>([]);
  const [historyLoading, setHistoryLoading] = useState(false);
  const [historyError, setHistoryError] = useState<string | null>(null);
  const [pendingLocationId, setPendingLocationId] = useState<string | null>(null);
  const [decisionNumberDraft, setDecisionNumberDraft] = useState("");
  const [assignmentReasonDraft, setAssignmentReasonDraft] = useState("");
  const [savingAssignment, setSavingAssignment] = useState(false);
  const [assignmentError, setAssignmentError] = useState<string | null>(null);
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSizeSetting, setPageSizeSetting] = useState("12");
  const [accountingAccountDraft, setAccountingAccountDraft] = useState("");
  const [savingAccountingAccount, setSavingAccountingAccount] = useState(false);
  const [editingAsset, setEditingAsset] = useState(false);
  const [savingAsset, setSavingAsset] = useState(false);
  const [editError, setEditError] = useState<string | null>(null);
  const [editForm, setEditForm] = useState({
    orderNumber: "",
    codificationCode: "",
    name: "",
    brand: "",
    model: "",
    serialNumber: "",
    categoryId: "",
    accountingAccount: "",
    supplierId: "",
    locationId: "",
    purchaseDate: "",
    purchasePrice: "",
    invoiceNumber: "",
    decisionNumber: "",
    assignmentReason: "",
  });

  const [showForm, setShowForm] = useState(false);
  const [showImportModal, setShowImportModal] = useState(false);
  const [showPrintModal, setShowPrintModal] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [uploadingImage, setUploadingImage] = useState(false);
  const [importStatus, setImportStatus] = useState<string | null>(null);

  const [form, setForm] = useState({
    orderNumber: "",
    barcodeMode: "GENERATED" as "GENERATED" | "PREDEFINED",
    barcode: "",
    codificationCode: "",
    imageUrl: "",
    name: "",
    brand: "",
    model: "",
    serialNumber: "",
    categoryId: "",
    accountingAccount: "",
    supplierId: "",
    locationId: "",
    purchaseDate: new Date().toISOString().slice(0, 10),
    purchasePrice: "",
    decisionNumber: "",
    assignmentReason: "",
  });

  const loadAll = async (q = "") => {
    const [assetsRes, settingsRes, locRes, companyRes] = await Promise.all([
      fetch(`/api/assets${q ? `?q=${encodeURIComponent(q)}` : ""}`),
      fetch("/api/settings"),
      fetch("/api/locations"),
      fetch("/api/company-profile"),
    ]);
    const assetsData = await assetsRes.json();
    const settingsData = await settingsRes.json();
    const locData = await locRes.json();
    const companyData = await companyRes.json();

    const loadedAssets: AssetItem[] = assetsData.assets || [];
    setAssets(loadedAssets);
    setCategories(settingsData.categories || []);
    setLocations(locData.locations || []);
    setSuppliers(locData.suppliers || []);
    if (companyData.profile) {
      setCompanyProfile(normalizeCompanyProfile(companyData.profile));
    }

    if (!form.categoryId && settingsData.categories?.length > 0) {
      const firstCategory = settingsData.categories[0];
      setForm((f) => ({
        ...f,
        categoryId: firstCategory.id,
        accountingAccount:
          f.accountingAccount || getSuggestedAccountingAccount(firstCategory.code) || "",
      }));
    }
    if (loadedAssets.length > 0 && !selectedAssetId) {
      setSelectedAssetId(loadedAssets[0].id);
    }
  };

  useEffect(() => {
    void loadAll();
  }, []);

  const groupedCategories = useMemo(() => {
    const groups = new Map<string, CategoryOption[]>();
    for (const cat of categories) {
      const fam = cat.family || "Général";
      if (!groups.has(fam)) groups.set(fam, []);
      groups.get(fam)!.push(cat);
    }
    return Array.from(groups.entries()).sort(([a], [b]) => a.localeCompare(b, "fr"));
  }, [categories]);

  const filteredAssets = useMemo(() => {
    const catFamilyMap = new Map(categories.map((c) => [c.id, c.family || "Général"]));
    return assets.filter((a) => {
      if (selectedFamily && catFamilyMap.get(a.category.id) !== selectedFamily) {
        return false;
      }
      if (selectedCategoryId && a.category.id !== selectedCategoryId) return false;
      if (selectedLocationId && a.location?.id !== selectedLocationId) return false;
      return true;
    });
  }, [assets, categories, selectedFamily, selectedCategoryId, selectedLocationId]);

  const pageSize = Number(pageSizeSetting);
  const pageCount = Math.max(1, Math.ceil(filteredAssets.length / pageSize));
  const safeCurrentPage = Math.min(currentPage, pageCount);
  const pageStart = (safeCurrentPage - 1) * pageSize;
  const pageAssets = filteredAssets.slice(pageStart, pageStart + pageSize);

  useEffect(() => {
    setCurrentPage(1);
  }, [search, selectedCategoryId, selectedLocationId, pageSizeSetting]);

  useEffect(() => {
    if (currentPage > pageCount) setCurrentPage(pageCount);
  }, [currentPage, pageCount]);

  const selectedAsset = useMemo(
    () => pageAssets.find((a) => a.id === selectedAssetId) ?? pageAssets[0] ?? null,
    [pageAssets, selectedAssetId]
  );

  useEffect(() => {
    if (pageAssets.length > 0 && !pageAssets.some((asset) => asset.id === selectedAssetId)) {
      setSelectedAssetId(pageAssets[0].id);
    }
  }, [pageAssets, selectedAssetId]);

  useEffect(() => {
    setAccountingAccountDraft(selectedAsset?.accountingAccount ?? "");
  }, [selectedAsset?.id, selectedAsset?.accountingAccount]);

  useEffect(() => {
    setPendingLocationId(null);
    setAssignmentError(null);
    setAssignmentHistory([]);
    if (!selectedAsset) return;

    let cancelled = false;
    setHistoryLoading(true);
    setHistoryError(null);
    void fetch(`/api/assets/${selectedAsset.id}`)
      .then(async (res) => {
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "Impossible de charger l’historique.");
        if (!cancelled) setAssignmentHistory(data.assignmentHistory || []);
      })
      .catch((err: unknown) => {
        if (!cancelled) setHistoryError(err instanceof Error ? err.message : "Erreur de chargement de l’historique.");
      })
      .finally(() => {
        if (!cancelled) setHistoryLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [selectedAsset?.id]);

  const handleImageUpload = async (
    file: File,
    onDone: (url: string) => void | Promise<void>
  ) => {
    setUploadingImage(true);
    try {
      const fd = new FormData();
      fd.append("file", file);
      const res = await fetch("/api/upload", { method: "POST", body: fd });
      const data = await res.json();
      if (res.ok && data.url) {
        await onDone(data.url);
      } else {
        setError(data.error || "Erreur upload image.");
      }
    } finally {
      setUploadingImage(false);
    }
  };

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    if (form.locationId && (!form.decisionNumber.trim() || !form.assignmentReason.trim())) {
      setError("Un numéro de décision et un motif sont obligatoires pour affecter l’article à un local.");
      return;
    }
    const res = await fetch("/api/assets", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ...form,
        orderNumber: form.orderNumber ? Number(form.orderNumber) : null,
        purchasePrice: Number(form.purchasePrice || 0),
        accountingAccount: form.accountingAccount,
      }),
    });
    const data = await res.json();
    if (!res.ok) {
      setError(data.error || "Erreur lors de la création.");
      return;
    }
    setShowForm(false);
    setForm((f) => ({
      ...f,
      orderNumber: "",
      barcode: "",
      codificationCode: "",
      imageUrl: "",
      name: "",
      brand: "",
      model: "",
      serialNumber: "",
      purchasePrice: "",
      decisionNumber: "",
      assignmentReason: "",
    }));
    await loadAll(search);
    if (data.asset?.id) setSelectedAssetId(data.asset.id);
  };

  const handleUpdateAssetImage = async (assetId: string, url: string) => {
    await fetch(`/api/assets/${assetId}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ imageUrl: url }),
    });
    await loadAll(search);
  };

  const beginReassignment = (newLocationId: string) => {
    if (!selectedAsset || newLocationId === (selectedAsset.location?.id ?? "")) return;
    setPendingLocationId(newLocationId);
    setDecisionNumberDraft("");
    setAssignmentReasonDraft("");
    setAssignmentError(null);
  };

  const handleReassign = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!selectedAsset || pendingLocationId === null) return;
    if (!decisionNumberDraft.trim() || !assignmentReasonDraft.trim()) {
      setAssignmentError("Le numéro de décision et le motif sont obligatoires.");
      return;
    }
    setSavingAssignment(true);
    setAssignmentError(null);
    const res = await fetch(`/api/assets/${selectedAsset.id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        locationId: pendingLocationId,
        decisionNumber: decisionNumberDraft.trim(),
        reason: assignmentReasonDraft.trim(),
      }),
    });
    const data = await res.json();
    setSavingAssignment(false);
    if (!res.ok) {
      setAssignmentError(data.error || "Impossible d’enregistrer la décision d’affectation.");
      return;
    }
    const assetId = selectedAsset.id;
    setPendingLocationId(null);
    await loadAll(search);
    const historyRes = await fetch(`/api/assets/${assetId}`);
    const historyData = await historyRes.json();
    if (historyRes.ok) setAssignmentHistory(historyData.assignmentHistory || []);
  };

  const handleSaveAccountingAccount = async (assetId: string) => {
    setSavingAccountingAccount(true);
    const res = await fetch(`/api/assets/${assetId}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ accountingAccount: accountingAccountDraft }),
    });
    const data = await res.json();
    setSavingAccountingAccount(false);
    if (!res.ok) {
      setError(data.error || "Impossible d'enregistrer le compte SCF.");
      return;
    }
    setError(null);
    await loadAll(search);
  };

  async function openEditAsset(asset: AssetItem) {
    setSelectedAssetId(asset.id);
    setEditError(null);
    const catFam = categories.find((c) => c.id === asset.category.id)?.family || "Général";
    setEditFamily(catFam);
    setEditForm({
      orderNumber: asset.orderNumber?.toString() ?? "",
      codificationCode: asset.codificationCode ?? "",
      name: asset.name,
      brand: asset.brand ?? "",
      model: asset.model ?? "",
      serialNumber: asset.serialNumber ?? "",
      categoryId: asset.category.id,
      accountingAccount: asset.accountingAccount ?? "",
      supplierId: asset.supplier?.id ?? "",
      locationId: asset.location?.id ?? "",
      purchaseDate: asset.purchaseDate.slice(0, 10),
      purchasePrice: String(asset.purchasePrice),
      invoiceNumber: asset.invoiceNumber ?? "",
      decisionNumber: "",
      assignmentReason: "",
    });
    setEditingAsset(true);
    await loadAll();

  }

  const handleSaveAsset = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedAsset) return;
    const locationChanged = editForm.locationId !== (selectedAsset.location?.id ?? "");
    if (locationChanged && (!editForm.decisionNumber.trim() || !editForm.assignmentReason.trim())) {
      setEditError("Un numéro de décision et un motif sont obligatoires pour changer le local.");
      return;
    }
    setSavingAsset(true);
    setEditError(null);
    const res = await fetch(`/api/assets/${selectedAsset.id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ...editForm,
        orderNumber: editForm.orderNumber ? Number(editForm.orderNumber) : null,
        purchasePrice: Number(editForm.purchasePrice),
        reason: editForm.assignmentReason,
      }),
    });
    const data = await res.json();
    setSavingAsset(false);
    if (!res.ok) {
      setEditError(data.error || "Impossible de modifier cet article.");
      return;
    }
    setEditingAsset(false);
    await loadAll(search);
    if (locationChanged) {
      const historyRes = await fetch(`/api/assets/${selectedAsset.id}`);
      const historyData = await historyRes.json();
      if (historyRes.ok) setAssignmentHistory(historyData.assignmentHistory || []);
    }
  };

  const handleReform = async (assetId: string) => {
    await fetch(`/api/assets/${assetId}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        status: "REFORMED",
        reformReason: "Réforme validée selon règles Settings",
      }),
    });
    await loadAll(search);
  };

  const downloadExcelTemplate = () => {
    const sample = [
      {
        N_Ordre: 1,
        Code_Barres_Unique: "4102200099",
        Code_Codification: "789090200",
        Designation: "Chevalet mobile NAUTILE",
        Categorie_Code: "BUR",
        Compte_Comptable_SCF: "21841",
        Local_Code: "BUR-101",
        Marque: "Nautile",
        Modele: "Standard",
        Numero_Serie: "SN-001",
        Date_Achat: "2026-01-15",
        Prix_Achat: 35000,
      },
    ];
    const ws = XLSX.utils.json_to_sheet(sample);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Modele_Equipements");
    XLSX.writeFile(wb, "modele_import_equipements.xlsx");
  };

  const handleExcelImport = async (file: File) => {
    setImportStatus("Lecture du fichier Excel...");
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf);
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet);

    const rows = rawRows.map((r) => ({
      orderNumber: r["N_Ordre"] ?? r["orderNumber"],
      barcode: r["Code_Barres_Unique"] ?? r["barcode"],
      codificationCode: r["Code_Codification"] ?? r["codificationCode"],
      name: r["Designation"] ?? r["name"],
      categoryCode: r["Categorie_Code"] ?? r["categoryCode"],
      accountingAccount: r["Compte_Comptable_SCF"] ?? r["accountingAccount"],
      locationCode: r["Local_Code"] ?? r["locationCode"],
      brand: r["Marque"] ?? r["brand"],
      model: r["Modele"] ?? r["model"],
      serialNumber: r["Numero_Serie"] ?? r["serialNumber"],
      purchaseDate: r["Date_Achat"] ?? r["purchaseDate"],
      purchasePrice: r["Prix_Achat"] ?? r["purchasePrice"],
    }));

    const res = await fetch("/api/assets/import", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ rows }),
    });
    const data = await res.json();
    if (!res.ok) {
      setImportStatus(`Erreur : ${data.error}`);
      return;
    }
    setImportStatus(
      `Import terminé : ${data.imported} unité(s) importée(s), ${
        data.skipped?.length ?? 0
      } ignorée(s).`
    );
    await loadAll(search);
  }

  return (
    <div className="space-y-5">
      {/* Barre supérieure */}
      <div className="no-print flex flex-wrap items-center justify-between gap-4">
        <div>
          <div className="flex items-center gap-2.5">
            <h1 className="text-2xl font-bold text-slate-900">
              Parc Unitaire, Codification &amp; Codes-Barres
            </h1>
            <span className="px-2.5 py-0.5 rounded-full bg-slate-900 text-white text-xs font-semibold">
              Nb unités : {filteredAssets.length}
            </span>
          </div>
          <p className="text-sm text-slate-500">
            Arbre de codification, aperçu photo des équipements, import Excel et étiquettes Code 128 uniques.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            onClick={() => {
              setImportStatus(null);
              setShowImportModal(true);
            }}
            className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg border border-slate-300 bg-white text-slate-700 text-sm font-medium hover:bg-slate-50"
          >
            <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
            Importer Excel
          </button>
          <button
            onClick={() => setShowPrintModal((v) => !v)}
            className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg border border-slate-300 bg-white text-slate-700 text-sm font-medium hover:bg-slate-50"
          >
            <Printer className="h-4 w-4" />
            Imprimer étiquettes
          </button>
          <button
            onClick={() => setShowForm((v) => !v)}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-semibold hover:bg-emerald-700"
          >
            <Plus className="h-4 w-4" />
            Nouvel équipement
          </button>
        </div>
      </div>

      {/* Modale Import Excel (inspirée d'El-Wassil) */}
      {showImportModal && (
        <div className="no-print fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xl max-w-lg w-full p-5 space-y-4">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h2 className="font-bold text-slate-900 flex items-center gap-2">
                <FileSpreadsheet className="h-5 w-5 text-emerald-600" />
                Importer les données au format Excel (Selon modèle)
              </h2>
              <button
                onClick={() => setShowImportModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <p className="text-xs text-slate-600">
              N.B : Le code-barres unique (ou le N° d&apos;ordre) identifie chaque unité physique.
              Si le code-barres est laissé vide, le système en génère un automatiquement.
            </p>

            <div className="flex items-center justify-between p-3 rounded-xl bg-slate-50 border border-slate-200">
              <span className="text-xs font-medium text-slate-700">
                Modèle Excel compatible :
              </span>
              <button
                type="button"
                onClick={downloadExcelTemplate}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-semibold"
              >
                <Download className="h-3.5 w-3.5" />
                Télécharger modèle (.xlsx)
              </button>
            </div>

            <label className="block border-2 border-dashed border-slate-300 rounded-xl p-6 text-center cursor-pointer hover:border-emerald-500 transition-colors">
              <Upload className="h-6 w-6 text-slate-400 mx-auto mb-2" />
              <div className="text-sm font-medium text-slate-700">
                Choisir un fichier Excel (.xlsx / .xls)
              </div>
              <input
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleExcelImport(f);
                }}
              />
            </label>

            {importStatus && (
              <div className="flex items-center gap-2 p-3 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-medium">
                <CheckCircle2 className="h-4 w-4 shrink-0" />
                {importStatus}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Planche d'impression des étiquettes */}
      {showPrintModal && (
        <div className="bg-white p-5 rounded-xl border border-slate-200 space-y-4">
          <div className="no-print flex items-center justify-between">
            <h2 className="font-semibold text-slate-900">
              Étiquettes Codes-barres prêtes à imprimer ({filteredAssets.length})
            </h2>
            <button
              onClick={() => window.print()}
              className="px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-semibold"
            >
              Imprimer la planche
            </button>
          </div>
          <CompanyPrintHeader profile={companyProfile} />
          <div className="flex flex-wrap gap-3">
            {filteredAssets.map((a) => (
              <BarcodeLabel
                key={a.id}
                value={a.barcode}
                title={a.name}
                locationCode={a.location?.code}
              />
            ))}
          </div>
          <CompanyPrintFooter profile={companyProfile} />
        </div>
      )}

      {/* Formulaire de création unitaire avec Image & Codification */}
      {showForm && (
        <form
          onSubmit={handleCreate}
          className="no-print bg-white p-5 rounded-xl border border-slate-200 shadow-sm space-y-4"
        >
          <h2 className="font-semibold text-slate-900">
            Enregistrer un équipement unitaire
          </h2>
          {error && (
            <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-sm">
              {error}
            </div>
          )}

          <div className="grid sm:grid-cols-4 gap-4">
            <label className="block text-xs">
              <span className="font-medium text-slate-700">N° d&apos;ordre</span>
              <input
                type="number"
                placeholder="ex: 1"
                value={form.orderNumber}
                onChange={(e) => setForm({ ...form, orderNumber: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Code Codification</span>
              <input
                type="text"
                placeholder="ex: 789090200"
                value={form.codificationCode}
                onChange={(e) => setForm({ ...form, codificationCode: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-mono"
              />
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Mode Code-barres</span>
              <select
                value={form.barcodeMode}
                onChange={(e) =>
                  setForm({
                    ...form,
                    barcodeMode: e.target.value as "GENERATED" | "PREDEFINED",
                  })
                }
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              >
                <option value="GENERATED">Générer automatiquement</option>
                <option value="PREDEFINED">Prédéfini (ex: 4102200023)</option>
              </select>
            </label>

            {form.barcodeMode === "PREDEFINED" ? (
              <label className="block text-xs">
                <span className="font-medium text-slate-700">Code-barres unique *</span>
                <input
                  type="text"
                  required
                  placeholder="ex: 4102200023"
                  value={form.barcode}
                  onChange={(e) => setForm({ ...form, barcode: e.target.value })}
                  className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-mono"
                />
              </label>
            ) : (
              <div className="text-xs flex items-end pb-2 text-slate-500">
                Code-barres unique attribué automatiquement à la création.
              </div>
            )}

            <label className="block text-xs sm:col-span-2">
              <span className="font-medium text-slate-700">Désignation *</span>
              <input
                type="text"
                required
                placeholder="ex: PC Portable Dell Latitude"
                value={form.name}
                onChange={(e) => setForm({ ...form, name: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Famille d&apos;article</span>
              <select
                value={formFamily}
                onChange={(e) => {
                  const fam = e.target.value;
                  setFormFamily(fam);
                  const matchingCats = fam
                    ? categories.filter((c) => (c.family || "Général") === fam)
                    : categories;
                  if (matchingCats.length > 0) {
                    const first = matchingCats[0];
                    setForm((current) => ({
                      ...current,
                      categoryId: first.id,
                      accountingAccount: getSuggestedAccountingAccount(first.code) ?? "",
                    }));
                  }
                }}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white"
              >
                <option value="">-- Toutes les familles --</option>
                {groupedCategories.map(([famName]) => (
                  <option key={famName} value={famName}>
                    {famName}
                  </option>
                ))}
              </select>
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Catégorie *</span>
              <select
                required
                value={form.categoryId}
                onChange={(e) => {
                  const categoryId = e.target.value;
                  const cat = categories.find((c) => c.id === categoryId);
                  const suggestedAccount = getSuggestedAccountingAccount(cat?.code);
                  if (cat?.family) setFormFamily(cat.family);
                  setForm((current) => ({
                    ...current,
                    categoryId,
                    accountingAccount: suggestedAccount ?? "",
                  }));
                }}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white"
              >
                {(formFamily
                  ? categories.filter((c) => (c.family || "Général") === formFamily)
                  : categories
                ).map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.code} — {c.name}
                  </option>
                ))}
              </select>
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Compte comptable SCF *</span>
              <input
                type="text"
                required
                inputMode="numeric"
                pattern="[0-9]{3,12}"
                title="Saisissez un compte SCF composé de 3 à 12 chiffres."
                placeholder="ex: 21832"
                value={form.accountingAccount}
                onChange={(e) => setForm({ ...form, accountingAccount: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-mono"
              />
              <span className="mt-1 block text-[11px] text-slate-500">
                Compte SCF suggéré selon la catégorie, modifiable par équipement.
              </span>
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Local d&apos;affectation</span>
              <select
                value={form.locationId}
                onChange={(e) => setForm({ ...form, locationId: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              >
                <option value="">-- En stock --</option>
                {locations.map((l) => (
                  <option key={l.id} value={l.id}>
                    {l.code} — {l.name}
                  </option>
                ))}
              </select>
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Fournisseur</span>
              <select
                value={form.supplierId}
                onChange={(e) => setForm({ ...form, supplierId: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              >
                <option value="">-- Non spécifié --</option>
                {suppliers.map((s) => (
                  <option key={s.id} value={s.id}>
                    {s.name}
                  </option>
                ))}
              </select>
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Date d&apos;achat *</span>
              <input
                type="date"
                required
                value={form.purchaseDate}
                onChange={(e) => setForm({ ...form, purchaseDate: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">Prix d&apos;achat *</span>
              <input
                type="number"
                required
                placeholder="ex: 120000"
                value={form.purchasePrice}
                onChange={(e) => setForm({ ...form, purchasePrice: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
            </label>

            <label className="block text-xs">
              <span className="font-medium text-slate-700">N° Décision {form.locationId ? "*" : ""}</span>
              <input
                type="text"
                required={Boolean(form.locationId)}
                placeholder="ex: DEC-2026-042"
                value={form.decisionNumber}
                onChange={(e) => setForm({ ...form, decisionNumber: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
            </label>

            <label className="block text-xs sm:col-span-2">
              <span className="font-medium text-slate-700">Motif de l’affectation {form.locationId ? "*" : ""}</span>
              <input
                type="text"
                required={Boolean(form.locationId)}
                placeholder="Ex. Affectation initiale selon décision de la direction"
                value={form.assignmentReason}
                onChange={(e) => setForm({ ...form, assignmentReason: e.target.value })}
                className="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
              />
              <span className="mt-1 block text-[11px] text-slate-500">
                Obligatoire lorsqu’un local est choisi. La date et l’auteur seront enregistrés automatiquement.
              </span>
            </label>

            {/* Champ Image de l'équipement */}
            <div className="sm:col-span-4 border-t border-slate-100 pt-3 flex flex-wrap items-center gap-4">
              <div className="flex-1 min-w-[240px]">
                <label className="block text-xs">
                  <span className="font-medium text-slate-700">
                    Image de l&apos;équipement (Upload ou URL)
                  </span>
                  <div className="mt-1 flex gap-2">
                    <input
                      type="text"
                      placeholder="/uploads/assets/... ou https://..."
                      value={form.imageUrl}
                      onChange={(e) => setForm({ ...form, imageUrl: e.target.value })}
                      className="flex-1 px-3 py-2 border border-slate-300 rounded-lg text-sm"
                    />
                    <label className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-semibold cursor-pointer">
                      <Upload className="h-3.5 w-3.5" />
                      {uploadingImage ? "Upload..." : "Choisir photo"}
                      <input
                        type="file"
                        accept="image/*"
                        className="hidden"
                        onChange={(e) => {
                          const file = e.target.files?.[0];
                          if (file) {
                            void handleImageUpload(file, (url) =>
                              setForm((f) => ({ ...f, imageUrl: url }))
                            );
                          }
                        }}
                      />
                    </label>
                  </div>
                </label>
              </div>
              {form.imageUrl && (
                <img
                  src={form.imageUrl}
                  alt="Aperçu"
                  className="h-14 w-14 object-cover rounded-lg border border-slate-200"
                />
              )}
            </div>
          </div>

          <div className="flex justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowForm(false)}
              className="px-4 py-2 rounded-lg border border-slate-300 text-sm"
            >
              Annuler
            </button>
            <button
              type="submit"
              className="px-4 py-2 rounded-lg bg-slate-900 text-white text-sm font-semibold"
            >
              Enregistrer l&apos;unité
            </button>
          </div>
        </form>
      )}

      {editingAsset && selectedAsset && (
        <div className="fixed inset-0 z-50 bg-slate-950/50 p-4 flex items-center justify-center">
          <form onSubmit={handleSaveAsset} className="w-full max-w-3xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white p-6 shadow-2xl space-y-5">
            <div className="flex items-start justify-between border-b border-slate-100 pb-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Modifier l’article</h2>
                <p className="mt-1 text-xs text-slate-500">Code-barres : <span className="font-mono">{selectedAsset.barcode}</span></p>
              </div>
              <button type="button" onClick={() => setEditingAsset(false)} aria-label="Fermer" className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100"><X className="h-5 w-5" /></button>
            </div>
            {editError && <div className="rounded-lg border border-rose-200 bg-rose-50 p-3 text-sm text-rose-800">{editError}</div>}
            <div className="grid gap-4 sm:grid-cols-2">
              <label className="block text-xs sm:col-span-2"><span className="font-medium text-slate-700">Désignation *</span><input required value={editForm.name} onChange={(e) => setEditForm({ ...editForm, name: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Famille d’article</span><select value={editFamily} onChange={(e) => { const fam = e.target.value; setEditFamily(fam); const matching = fam ? categories.filter((c) => (c.family || "Général") === fam) : categories; if (matching.length > 0) { const first = matching[0]; setEditForm((current) => ({ ...current, categoryId: first.id, accountingAccount: getSuggestedAccountingAccount(first.code) ?? "" })); } }} className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm"><option value="">Toutes les familles</option>{groupedCategories.map(([famName]) => <option key={famName} value={famName}>{famName}</option>)}</select></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Catégorie *</span><select required value={editForm.categoryId} onChange={(e) => { const categoryId = e.target.value; const cat = categories.find((c) => c.id === categoryId); if (cat?.family) setEditFamily(cat.family); setEditForm((current) => ({ ...current, categoryId, accountingAccount: getSuggestedAccountingAccount(cat?.code) ?? "" })); }} className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm">{(editFamily ? categories.filter((c) => (c.family || "Général") === editFamily) : categories).map((category) => <option key={category.id} value={category.id}>{category.code} — {category.name}</option>)}</select></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Compte comptable SCF *</span><input required inputMode="numeric" pattern="[0-9]{3,12}" value={editForm.accountingAccount} onChange={(e) => setEditForm({ ...editForm, accountingAccount: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 font-mono text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Marque</span><input value={editForm.brand} onChange={(e) => setEditForm({ ...editForm, brand: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Modèle</span><input value={editForm.model} onChange={(e) => setEditForm({ ...editForm, model: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">N° de série</span><input value={editForm.serialNumber} onChange={(e) => setEditForm({ ...editForm, serialNumber: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">N° d’ordre</span><input type="number" min="1" value={editForm.orderNumber} onChange={(e) => setEditForm({ ...editForm, orderNumber: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Code de codification</span><input value={editForm.codificationCode} onChange={(e) => setEditForm({ ...editForm, codificationCode: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 font-mono text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Date d’achat *</span><input type="date" required value={editForm.purchaseDate} onChange={(e) => setEditForm({ ...editForm, purchaseDate: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Prix d’achat (DA) *</span><input type="number" min="0" step="0.01" required value={editForm.purchasePrice} onChange={(e) => setEditForm({ ...editForm, purchasePrice: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">N° de facture</span><input value={editForm.invoiceNumber} onChange={(e) => setEditForm({ ...editForm, invoiceNumber: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" /></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Fournisseur</span><select value={editForm.supplierId} onChange={(e) => setEditForm({ ...editForm, supplierId: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm"><option value="">Non spécifié</option>{suppliers.map((supplier) => <option key={supplier.id} value={supplier.id}>{supplier.name}</option>)}</select></label>
              <label className="block text-xs"><span className="font-medium text-slate-700">Local d’affectation</span><select value={editForm.locationId} onChange={(e) => setEditForm({ ...editForm, locationId: e.target.value })} className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm"><option value="">En stock</option>{locations.map((location) => <option key={location.id} value={location.id}>{location.code} — {location.name}</option>)}</select></label>
              {editForm.locationId !== (selectedAsset.location?.id ?? "") && (
                <>
                  <label className="block text-xs">
                    <span className="font-medium text-slate-700">N° Décision d’affectation *</span>
                    <input required value={editForm.decisionNumber} onChange={(e) => setEditForm({ ...editForm, decisionNumber: e.target.value })} placeholder="Ex. DEC-2026-042" className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" />
                  </label>
                  <label className="block text-xs sm:col-span-2">
                    <span className="font-medium text-slate-700">Motif de la mutation *</span>
                    <input required value={editForm.assignmentReason} onChange={(e) => setEditForm({ ...editForm, assignmentReason: e.target.value })} placeholder="Motif de l’affectation ou du changement de local" className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm" />
                  </label>
                </>
              )}
            </div>
            <div className="flex justify-end gap-2 border-t border-slate-100 pt-4">
              <button type="button" onClick={() => setEditingAsset(false)} className="rounded-lg border border-slate-300 px-4 py-2 text-sm">Annuler</button>
              <button type="submit" disabled={savingAsset} className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white disabled:opacity-50">{savingAsset ? "Enregistrement…" : "Enregistrer les modifications"}</button>
            </div>
          </form>
        </div>
      )}

      {/* Disposition 3 colonnes inspirée d'El-Wassil 7.5 */}
      <div className="no-print grid gap-4 items-stretch lg:grid-cols-[2.55fr_6.9fr_3fr]">
        {/* Colonne Gauche : Arbre de la codification & Recherche */}
        <div
          className="min-h-[420px] overflow-y-auto rounded-xl border border-slate-200 bg-white p-4 shadow-sm space-y-4"
          style={{ height: "calc(100dvh - 140px)" }}
        >
          <div className="flex items-center gap-2 border border-slate-200 rounded-lg px-2.5 py-1.5 bg-slate-50">
            <Search className="h-4 w-4 text-slate-400 shrink-0" />
            <input
              type="text"
              placeholder="Code, codification, nom..."
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                void loadAll(e.target.value);
              }}
              className="w-full text-xs bg-transparent outline-none"
            />
          </div>

          <div>
            <label className="text-[11px] font-semibold uppercase text-slate-500">
              Filtrer par local
            </label>
            <select
              value={selectedLocationId}
              onChange={(e) => setSelectedLocationId(e.target.value)}
              className="mt-1 w-full px-2.5 py-1.5 border border-slate-200 rounded-lg text-xs bg-white"
            >
              <option value="">Tous les locaux</option>
              {locations.map((l) => (
                <option key={l.id} value={l.id}>
                  {l.code} — {l.name}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1.5">
            <div className="flex items-center gap-1.5 text-xs font-bold uppercase tracking-wider text-slate-600 pb-1 border-b border-slate-100">
              <FolderTree className="h-4 w-4 text-emerald-600" />
              Arbre de codification
            </div>

            <button
              onClick={() => {
                setSelectedFamily("");
                setSelectedCategoryId("");
              }}
              className={`w-full flex items-center justify-between px-2.5 py-1.5 rounded-lg text-xs font-medium ${
                selectedFamily === "" && selectedCategoryId === ""
                  ? "bg-emerald-50 text-emerald-800 font-semibold"
                  : "text-slate-700 hover:bg-slate-50"
              }`}
            >
              <span className="flex items-center gap-1.5">
                <FolderOpen className="h-3.5 w-3.5" />
                Toutes les familles
              </span>
              <span className="text-[11px] text-slate-500">{assets.length}</span>
            </button>

            <div className="space-y-2 pt-1">
              {groupedCategories.map(([famName, famCats]) => {
                const famCatIds = new Set(famCats.map((c) => c.id));
                const famCount = assets.filter((a) => famCatIds.has(a.category.id)).length;
                const famActive = selectedFamily === famName && selectedCategoryId === "";
                return (
                  <div key={famName} className="space-y-1">
                    <button
                      onClick={() => {
                        setSelectedFamily(famName);
                        setSelectedCategoryId("");
                      }}
                      className={`w-full flex items-center justify-between px-2.5 py-1.5 rounded-lg text-xs font-semibold text-left ${
                        famActive
                          ? "bg-slate-900 text-white"
                          : "bg-slate-100 text-slate-800 hover:bg-slate-200"
                      }`}
                    >
                      <span className="truncate">{famName}</span>
                      <span className="text-[11px] opacity-75 ml-1">{famCount}</span>
                    </button>

                    <div className="pl-2 space-y-0.5 border-l border-slate-200 ml-2">
                      {famCats.map((cat) => {
                        const count = assets.filter((a) => a.category.id === cat.id).length;
                        const active = selectedCategoryId === cat.id;
                        return (
                          <button
                            key={cat.id}
                            onClick={() => {
                              setSelectedFamily("");
                              setSelectedCategoryId(cat.id);
                            }}
                            className={`w-full flex items-center justify-between px-2 py-1 rounded-md text-[11px] text-left ${
                              active
                                ? "bg-emerald-600 text-white font-semibold"
                                : "text-slate-600 hover:bg-slate-100"
                            }`}
                          >
                            <span className="truncate">
                              <span className="font-mono opacity-75 mr-1">{cat.code}</span>-{" "}
                              {cat.name}
                            </span>
                            <span className="text-[10px] opacity-75 ml-1">{count}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        {/* Colonne Centrale : Tableau des unités */}
        <div
          className="flex min-h-[420px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm"
          style={{ height: "calc(100dvh - 140px)" }}
        >
          <div className="min-h-0 flex-1 overflow-auto">
          <table className="w-full text-xs text-left">
            <thead className="bg-slate-50 text-slate-600 uppercase border-b border-slate-200">
              <tr>
                <th className="px-3 py-2.5">N°</th>
                <th className="px-3 py-2.5">Img</th>
                <th className="px-3 py-2.5">Code-barres / Codif.</th>
                <th className="px-3 py-2.5">Désignation</th>
                <th className="px-3 py-2.5">Compte SCF</th>
                <th className="px-3 py-2.5">Local</th>
                <th className="px-3 py-2.5">VNC</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
                {pageAssets.map((asset, idx) => {
                  const isSelected = selectedAsset?.id === asset.id;
                  return (
                    <tr
                      key={asset.id}
                      onClick={() => setSelectedAssetId(asset.id)}
                      onDoubleClick={() => void openEditAsset(asset)}
                      title="Cliquer pour sélectionner · Double-cliquer pour modifier"
                      className={`cursor-pointer transition-colors ${
                        isSelected ? "bg-sky-50" : "hover:bg-slate-50"
                      }`}
                    >
                      <td className="px-3 py-2.5 font-mono text-slate-400">
                        {asset.orderNumber ?? pageStart + idx + 1}
                      </td>
                      <td className="px-3 py-2.5">
                        {asset.imageUrl ? (
                          <img src={asset.imageUrl} alt={asset.name} className="h-9 w-9 rounded object-cover border border-slate-200" />
                        ) : (
                          <div className="h-9 w-9 rounded bg-slate-100 flex items-center justify-center text-slate-400">
                            <ImageIcon className="h-4 w-4" />
                          </div>
                        )}
                      </td>
                      <td className="px-3 py-2.5 font-mono font-bold text-slate-900">
                        {asset.barcode}
                        {asset.codificationCode && (
                          <div className="text-[10px] font-mono text-slate-500">
                            Codif: {asset.codificationCode}
                          </div>
                        )}
                      </td>
                      <td className="px-3 py-2.5">
                        <div className="font-semibold text-slate-900">{asset.name}</div>
                        <div className="text-[11px] text-slate-500">{asset.category.name}</div>
                      </td>
                      <td className="px-3 py-2.5 font-mono">
                        {asset.accountingAccount || <span className="text-amber-700">À renseigner</span>}
                      </td>
                      <td className="px-3 py-2.5">
                        {asset.location ? (
                          <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-800 font-medium">
                            {asset.location.code}
                          </span>
                        ) : (
                          <span className="text-slate-400">Stock</span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 font-semibold text-slate-800">
                        {asset.depreciation?.netBookValue.toLocaleString("fr-FR") ?? asset.purchasePrice.toLocaleString("fr-FR")}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-white px-3 py-2.5 text-xs">
            <div className="text-slate-500">
              Articles {filteredAssets.length === 0 ? 0 : pageStart + 1}–{Math.min(pageStart + pageSize, filteredAssets.length)} sur {filteredAssets.length}
              <span className="ml-1 text-slate-400">· {pageSize} lignes/page</span>
            </div>
            <div className="flex items-center gap-2">
              <label className="flex items-center gap-1.5 text-slate-500">
                Lignes
                <select
                  value={pageSizeSetting}
                  onChange={(e) => setPageSizeSetting(e.target.value)}
                  className="rounded-md border border-slate-300 bg-white px-2 py-1 text-xs text-slate-700"
                  aria-label="Nombre de lignes par page"
                >
                  <option value="12">12</option>
                  <option value="24">24</option>
                  <option value="50">50</option>
                </select>
              </label>
              <button
                type="button"
                onClick={() => setCurrentPage((page) => Math.max(1, page - 1))}
                disabled={safeCurrentPage <= 1}
                aria-label="Page précédente"
                className="rounded-md border border-slate-300 p-1 text-slate-700 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40"
              >
                <ChevronLeft className="h-4 w-4" />
              </button>
              <span className="min-w-[4.5rem] text-center font-medium text-slate-700">{safeCurrentPage} / {pageCount}</span>
              <button
                type="button"
                onClick={() => setCurrentPage((page) => Math.min(pageCount, page + 1))}
                disabled={safeCurrentPage >= pageCount}
                aria-label="Page suivante"
                className="rounded-md border border-slate-300 p-1 text-slate-700 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40"
              >
                <ChevronRight className="h-4 w-4" />
              </button>
            </div>
          </div>
        </div>

        {/* Colonne Droite : Aperçu Image & Fiche Unitaire (style El-Wassil) */}
        <div
          className="min-h-[420px] overflow-y-auto rounded-xl border border-slate-200 bg-white p-4 shadow-sm space-y-4"
          style={{ height: "calc(100dvh - 140px)" }}
        >
          {selectedAsset ? (
            <>
              <div className="border-b border-slate-100 pb-2">
                <div className="text-[11px] font-semibold uppercase text-slate-400">
                  Fiche Unitaire Sélectionnée
                </div>
                <div className="font-bold text-slate-900 text-sm mt-0.5">
                  {selectedAsset.name}
                </div>
                <button
                  type="button"
                  onClick={() => openEditAsset(selectedAsset)}
                  className="mt-2 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  <Pencil className="h-3.5 w-3.5" />
                  Modifier l’article
                </button>
              </div>

              {/* Grande vignette Image de l'équipement */}
              <div className="space-y-2">
                <div className="aspect-video w-full rounded-xl border border-slate-200 bg-slate-50 overflow-hidden flex items-center justify-center">
                  {selectedAsset.imageUrl ? (
                    <img
                      src={selectedAsset.imageUrl}
                      alt={selectedAsset.name}
                      className="w-full h-full object-contain"
                    />
                  ) : (
                    <div className="text-center text-slate-400 text-xs space-y-1">
                      <ImageIcon className="h-8 w-8 mx-auto opacity-50" />
                      <div>Aucune image associée</div>
                    </div>
                  )}
                </div>

                <label className="w-full flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-medium text-slate-700 cursor-pointer">
                  <Upload className="h-3.5 w-3.5" />
                  {selectedAsset.imageUrl ? "Changer l'image" : "Ajouter une image"}
                  <input
                    type="file"
                    accept="image/*"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) {
                        void handleImageUpload(f, (url) =>
                          handleUpdateAssetImage(selectedAsset.id, url)
                        );
                      }
                    }}
                  />
                </label>
              </div>

              {/* Étiquette Code-barres */}
              <div className="flex justify-center">
                <BarcodeLabel
                  value={selectedAsset.barcode}
                  title={selectedAsset.name}
                  locationCode={selectedAsset.location?.code}
                />
              </div>

              {/* Détails & Actions */}
              <div className="text-xs space-y-1.5 border-t border-slate-100 pt-3">
                <div className="flex justify-between">
                  <span className="text-slate-500">Statut :</span>
                  <span className="font-semibold text-slate-900">
                    {selectedAsset.status}
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Valeur d&apos;achat :</span>
                  <span className="font-medium">
                    {selectedAsset.purchasePrice.toLocaleString("fr-FR")}
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Compte comptable SCF :</span>
                  <span className="font-mono font-semibold">
                    {selectedAsset.accountingAccount || "À renseigner"}
                  </span>
                </div>
                {selectedAsset.depreciation && (
                  <div className="flex justify-between">
                    <span className="text-slate-500">VNC actuelle :</span>
                    <span className="font-bold text-emerald-700">
                      {selectedAsset.depreciation.netBookValue.toLocaleString("fr-FR")} (
                      {selectedAsset.depreciation.depreciationProgressPercent}%)
                    </span>
                  </div>
                )}
              </div>

              <details className="border-t border-slate-100 pt-3">
                <summary className="cursor-pointer text-xs font-semibold text-slate-700">
                  Historique des mouvements ({assignmentHistory.length})
                </summary>
                <div className="mt-3">
                  {historyLoading ? (
                    <p className="text-xs text-slate-500">Chargement de l’historique…</p>
                  ) : historyError ? (
                    <p role="alert" className="text-xs text-rose-700">{historyError}</p>
                  ) : assignmentHistory.length === 0 ? (
                    <p className="text-xs text-slate-500">Aucun mouvement enregistré pour cet équipement.</p>
                  ) : (
                    <ol className="space-y-3 border-l border-slate-200 pl-3">
                      {assignmentHistory.map((movement) => (
                        <li key={movement.id} className="relative space-y-1 text-xs">
                          <span className="absolute -left-[1.05rem] top-1 h-2 w-2 rounded-full bg-sky-500 ring-2 ring-white" />
                          <time className="text-[11px] text-slate-500" dateTime={movement.assignedAt}>
                            {new Date(movement.assignedAt).toLocaleString("fr-FR")}
                          </time>
                          <p className="font-medium text-slate-800">
                            {movement.fromLocation ? `${movement.fromLocation.code} — ${movement.fromLocation.name}` : "En stock"}
                            {" → "}
                            {movement.toLocation ? `${movement.toLocation.code} — ${movement.toLocation.name}` : "En stock"}
                          </p>
                          {movement.decisionNumber && <p className="font-mono text-slate-600">Décision : {movement.decisionNumber}</p>}
                          {movement.reason && <p className="text-slate-600">{movement.reason}</p>}
                          <p className="text-[11px] text-slate-500">Saisi par {movement.assignedBy.name}</p>
                        </li>
                      ))}
                    </ol>
                  )}
                </div>
              </details>

              <div className="space-y-2 border-t border-slate-100 pt-3">
                <label className="block text-xs">
                  <span className="text-slate-500 font-medium">Compte comptable SCF</span>
                  <div className="mt-1 flex gap-2">
                    <input
                      type="text"
                      inputMode="numeric"
                      pattern="[0-9]{3,12}"
                      required
                      value={accountingAccountDraft}
                      onChange={(e) => setAccountingAccountDraft(e.target.value)}
                      className="min-w-0 flex-1 text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 font-mono"
                    />
                    <button
                      type="button"
                      disabled={savingAccountingAccount || !/^[0-9]{3,12}$/.test(accountingAccountDraft)}
                      onClick={() => void handleSaveAccountingAccount(selectedAsset.id)}
                      className="px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-semibold disabled:opacity-50"
                    >
                      {savingAccountingAccount ? "..." : "Enregistrer"}
                    </button>
                  </div>
                </label>
                <label className="block text-xs">
                  <span className="text-slate-500 font-medium flex items-center gap-1">
                    <ArrowRightLeft className="h-3.5 w-3.5" />
                    Affectation / Mutation de local
                  </span>
                  <select
                    value={selectedAsset.location?.id ?? ""}
                    onChange={(e) => beginReassignment(e.target.value)}
                    className="mt-1 w-full text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white"
                  >
                    <option value="">-- En stock --</option>
                    {locations.map((l) => (
                      <option key={l.id} value={l.id}>
                        {l.code} — {l.name}
                      </option>
                    ))}
                  </select>
                </label>

                {pendingLocationId !== null && (
                  <form onSubmit={handleReassign} className="space-y-2 rounded-lg border border-sky-200 bg-sky-50 p-3">
                    <div className="text-xs font-semibold text-sky-900">
                      Décision pour : {locations.find((location) => location.id === pendingLocationId)?.name ?? "En stock"}
                    </div>
                    {assignmentError && <p role="alert" className="text-xs text-rose-700">{assignmentError}</p>}
                    <label className="block text-xs">
                      <span className="font-medium text-slate-700">N° de décision *</span>
                      <input required value={decisionNumberDraft} onChange={(e) => setDecisionNumberDraft(e.target.value)} placeholder="Ex. MUT-2026-042" className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5" />
                    </label>
                    <label className="block text-xs">
                      <span className="font-medium text-slate-700">Motif *</span>
                      <textarea required rows={2} value={assignmentReasonDraft} onChange={(e) => setAssignmentReasonDraft(e.target.value)} placeholder="Motif de l’affectation ou de la mutation" className="mt-1 w-full resize-y rounded-lg border border-slate-300 bg-white px-2.5 py-1.5" />
                    </label>
                    <div className="flex justify-end gap-2">
                      <button type="button" onClick={() => setPendingLocationId(null)} className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700">Annuler</button>
                      <button type="submit" disabled={savingAssignment} className="rounded-md bg-sky-700 px-2.5 py-1.5 text-xs font-semibold text-white disabled:opacity-50">{savingAssignment ? "Enregistrement…" : "Créer la décision"}</button>
                    </div>
                  </form>
                )}

                {selectedAsset.depreciation?.recommendReform &&
                  selectedAsset.status !== "REFORMED" && (
                    <button
                      onClick={() => void handleReform(selectedAsset.id)}
                      className="w-full flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-amber-100 text-amber-900 text-xs font-semibold hover:bg-amber-200"
                    >
                      <AlertTriangle className="h-3.5 w-3.5" />
                      Valider la réforme
                    </button>
                  )}
              </div>
            </>
          ) : (
            <div className="text-xs text-slate-400 text-center py-8">
              Sélectionnez un équipement dans la liste pour afficher son aperçu.
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
