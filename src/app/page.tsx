"use client";

import React, { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Plus,
  Edit2,
  Trash2,
  X,
  Search,
  Briefcase,
  Building2,
  Calendar,
  Link,
  Download,
  FileSpreadsheet,
  CheckCircle,
  Globe,
  Mail,
  Lock,
  Unlock,
} from "lucide-react";

// --- Types & Interfaces ---
interface JobApplication {
  id: number;
  companyName: string;
  position: string;
  howFound: string;
  appliedDate: string;
  applyThrough: string;
  jobDescription: string;
  status: string;
}

interface FormData {
  companyName: string;
  position: string;
  howFound: string;
  appliedDate: string;
  applyThrough: string;
  jobDescription: string;
  status: string;
}

// --- Dropdown Options ---
const POSITION_OPTIONS = [
  "QA Engineer",
  "Intern QA Engineer",
  "Software Engineer",
  "Frontend Developer",
  "Backend Developer",
  "Full Stack Developer",
  "Other",
];
const SOURCE_OPTIONS = [
  "LinkedIn",
  "Google",
  "XpressJobs",
  "WhatsApp",
  "IT Jobs",
  "TopJobs",
  "Other",
];
const APPLIED_THROUGH_OPTIONS = [
  "Email",
  "Company Website",
  "Career Website",
  "LinkedIn Easy Apply",
  "Referral",
  "Other",
];
const STATUS_OPTIONS = [
  "Applied",
  "Under Review",
  "Interview Scheduled",
  "Interviewed",
  "Offer Received",
  "Accepted",
  "Rejected",
  "Withdrawn",
];

const JobTrackerApp = () => {
  const [applications, setApplications] = useState<JobApplication[]>([]);
  const [showForm, setShowForm] = useState<boolean>(false);
  const [editingId, setEditingId] = useState<number | null>(null);

  // New state to control if the form is in "Read Only" mode
  const [isReadOnly, setIsReadOnly] = useState<boolean>(false);

  const [searchTerm, setSearchTerm] = useState<string>("");
  const [filterStatus, setFilterStatus] = useState<string>("All");
  const [notification, setNotification] = useState<{
    message: string;
    type: "success" | "error";
  } | null>(null);

  const [formData, setFormData] = useState<FormData>({
    companyName: "",
    position: "",
    howFound: "",
    appliedDate: new Date().toISOString().split("T")[0],
    applyThrough: "",
    jobDescription: "",
    status: "Applied",
  });

  // --- Notification Helper ---
  const showNotification = (
    msg: string,
    type: "success" | "error" = "success"
  ) => {
    setNotification({ message: msg, type });
    setTimeout(() => setNotification(null), 3000);
  };

  // --- Local Storage Logic ---
  useEffect(() => {
    if (typeof window !== "undefined") {
      const saved = localStorage.getItem("jobApplications");
      if (saved) {
        try {
          setApplications(JSON.parse(saved));
        } catch (e) {
          console.error(e);
        }
      }
    }
  }, []);

  useEffect(() => {
    if (typeof window !== "undefined") {
      localStorage.setItem("jobApplications", JSON.stringify(applications));
    }
  }, [applications]);

  // --- Excel Export ---
  const exportToExcel = () => {
    if (applications.length === 0) {
      showNotification("No data to export!", "error");
      return;
    }
    const worksheet = XLSX.utils.json_to_sheet(applications);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Job Applications");
    const date = new Date().toISOString().split("T")[0];
    XLSX.writeFile(workbook, `Job_Applications_${date}.xlsx`);
    showNotification("Excel file downloaded successfully!");
  };

  // --- Form Logic ---
  const openNewApplicationForm = () => {
    setFormData({
      companyName: "",
      position: "",
      howFound: "",
      appliedDate: new Date().toISOString().split("T")[0],
      applyThrough: "",
      jobDescription: "",
      status: "Applied",
    });
    setEditingId(null);
    setIsReadOnly(false); // New items are always editable
    setShowForm(true);
  };

  const openDetailsModal = (app: JobApplication) => {
    setFormData(app);
    setEditingId(app.id);
    setIsReadOnly(true); // Default to read-only when viewing details
    setShowForm(true);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formData.companyName || !formData.position) {
      showNotification("Company and Position are required", "error");
      return;
    }

    if (editingId) {
      setApplications(
        applications.map((app) =>
          app.id === editingId ? { ...formData, id: editingId } : app
        )
      );
      showNotification(
        isReadOnly ? "Status updated!" : "Details updated successfully!"
      );
    } else {
      setApplications([{ ...formData, id: Date.now() }, ...applications]);
      showNotification("New application added!");
    }
    closeForm();
  };

  const closeForm = () => {
    setShowForm(false);
    setEditingId(null);
    setIsReadOnly(false);
  };

  const handleDelete = (e: React.MouseEvent, id: number) => {
    e.stopPropagation(); // Prevent clicking the card behind the trash button
    if (window.confirm("Are you sure you want to delete this?")) {
      setApplications(applications.filter((app) => app.id !== id));
      showNotification("Application deleted.");
    }
  };

  const getStatusStyle = (status: string): string => {
    const styles: Record<string, string> = {
      Applied: "bg-blue-100 text-blue-700 border-blue-200",
      "Interview Scheduled": "bg-purple-100 text-purple-700 border-purple-200",
      "Offer Received": "bg-emerald-100 text-emerald-700 border-emerald-200",
      Rejected: "bg-red-100 text-red-700 border-red-200",
      Accepted: "bg-green-600 text-white border-green-700",
    };
    return styles[status] || "bg-slate-100 text-slate-700 border-slate-200";
  };

  const filteredApplications = applications.filter((app) => {
    const matchesSearch =
      app.companyName.toLowerCase().includes(searchTerm.toLowerCase()) ||
      app.position.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesStatus = filterStatus === "All" || app.status === filterStatus;
    return matchesSearch && matchesStatus;
  });

  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900 pb-20 relative">
      {/* Toast Notification */}
      {notification && (
        <div
          className={`fixed top-4 left-1/2 -translate-x-1/2 z-[60] px-6 py-3 rounded-full shadow-xl flex items-center gap-2 animate-in slide-in-from-top-4 duration-300 ${
            notification.type === "success"
              ? "bg-slate-900 text-white"
              : "bg-red-500 text-white"
          }`}
        >
          {notification.type === "success" ? (
            <CheckCircle size={18} />
          ) : (
            <X size={18} />
          )}
          <span className="font-medium text-sm">{notification.message}</span>
        </div>
      )}

      {/* Navbar */}
      <nav className="sticky top-0 z-10 bg-white/80 backdrop-blur-md border-b border-slate-200 px-6 py-4 shadow-sm">
        <div className="max-w-6xl mx-auto flex flex-col md:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-2">
            <div className="bg-gradient-to-br from-indigo-600 to-purple-600 p-2 rounded-lg shadow-lg">
              <Briefcase className="text-white" size={24} />
            </div>
            <h1 className="text-2xl font-bold tracking-tight bg-clip-text text-transparent bg-gradient-to-r from-indigo-700 to-purple-700">
              CareerPipeline
            </h1>
          </div>

          <div className="flex items-center gap-3 w-full md:w-auto">
            <button
              onClick={exportToExcel}
              className="bg-emerald-600 hover:bg-emerald-700 hover:scale-105 active:scale-95 text-white px-4 py-2 rounded-full flex items-center gap-2 transition-all shadow-md text-sm font-medium"
            >
              <FileSpreadsheet size={18} />{" "}
              <span className="hidden sm:inline">Export Excel</span>
            </button>

            <div className="relative flex-1">
              <Search
                className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"
                size={18}
              />
              <input
                type="text"
                placeholder="Search..."
                className="w-full md:w-64 pl-10 pr-4 py-2 bg-slate-100 border-transparent rounded-full focus:bg-white focus:ring-2 focus:ring-indigo-500 transition-all text-sm outline-none"
                onChange={(e) => setSearchTerm(e.target.value)}
              />
            </div>
            <button
              onClick={openNewApplicationForm}
              className="bg-indigo-600 hover:bg-indigo-700 hover:scale-105 active:scale-95 text-white px-4 py-2 rounded-full flex items-center gap-2 transition-all shadow-md font-medium"
            >
              <Plus size={18} />{" "}
              <span className="hidden sm:inline">Add Job</span>
            </button>
          </div>
        </div>
      </nav>

      <main className="max-w-6xl mx-auto p-6">
        {/* Stats Header */}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-8">
          {[
            {
              label: "Total",
              value: applications.length,
              color: "text-slate-600",
              bg: "bg-slate-50",
            },
            {
              label: "Active",
              value: applications.filter((a) =>
                ["Applied", "Interview Scheduled"].includes(a.status)
              ).length,
              color: "text-indigo-600",
              bg: "bg-indigo-50",
            },
            {
              label: "Interviews",
              value: applications.filter(
                (a) =>
                  a.status === "Interviewed" ||
                  a.status === "Interview Scheduled"
              ).length,
              color: "text-amber-600",
              bg: "bg-amber-50",
            },
            {
              label: "Offers",
              value: applications.filter((a) => a.status === "Offer Received")
                .length,
              color: "text-emerald-600",
              bg: "bg-emerald-50",
            },
          ].map((stat, i) => (
            <div
              key={i}
              className={`p-4 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-shadow ${stat.bg}`}
            >
              <p className="text-xs font-bold text-slate-500 uppercase tracking-wider">
                {stat.label}
              </p>
              <p className={`text-3xl font-extrabold ${stat.color} mt-1`}>
                {stat.value}
              </p>
            </div>
          ))}
        </div>

        {/* Filters */}
        <div className="flex gap-2 mb-6 overflow-x-auto pb-2 scrollbar-hide">
          {["All", ...STATUS_OPTIONS].map((status) => (
            <button
              key={status}
              onClick={() => setFilterStatus(status)}
              className={`px-4 py-1.5 rounded-full text-sm font-medium whitespace-nowrap transition-all duration-200 ${
                filterStatus === status
                  ? "bg-slate-900 text-white shadow-md scale-105"
                  : "bg-white text-slate-600 border border-slate-200 hover:border-slate-300 hover:bg-slate-50"
              }`}
            >
              {status}
            </button>
          ))}
        </div>

        {/* Application List */}
        <div className="grid grid-cols-1 gap-4">
          {filteredApplications.length === 0 ? (
            <div className="text-center py-20 bg-white rounded-3xl border-2 border-dashed border-slate-300">
              <Building2 className="text-slate-300 mx-auto mb-4" size={40} />
              <p className="text-slate-500 font-medium">
                No applications found.
              </p>
            </div>
          ) : (
            filteredApplications.map((app) => (
              <div
                key={app.id}
                onClick={() => openDetailsModal(app)}
                className="group bg-white rounded-2xl border border-slate-200 p-5 hover:border-indigo-300 transition-all duration-200 shadow-sm hover:shadow-lg cursor-pointer"
              >
                <div className="flex flex-col md:flex-row justify-between items-start gap-4">
                  <div className="flex gap-4 w-full">
                    <div className="w-14 h-14 bg-gradient-to-br from-indigo-50 to-blue-50 rounded-2xl flex items-center justify-center text-indigo-600 shadow-sm shrink-0">
                      <Building2 size={28} />
                    </div>
                    <div className="flex-1">
                      <div className="flex justify-between items-start">
                        <h3 className="font-bold text-xl text-slate-800 leading-tight">
                          {app.companyName}
                        </h3>
                        <span
                          className={`md:hidden px-3 py-1 rounded-full text-[10px] font-bold border uppercase tracking-wide ${getStatusStyle(
                            app.status
                          )}`}
                        >
                          {app.status}
                        </span>
                      </div>
                      <p className="text-indigo-600 font-semibold">
                        {app.position}
                      </p>
                      <div className="flex flex-wrap items-center gap-x-4 gap-y-2 mt-3 text-xs text-slate-500 font-medium">
                        <span className="flex items-center gap-1.5 bg-slate-50 px-2 py-1 rounded-md border border-slate-100">
                          <Calendar size={14} /> {app.appliedDate}
                        </span>
                        <span className="flex items-center gap-1.5 bg-slate-50 px-2 py-1 rounded-md border border-slate-100">
                          <Globe size={14} /> {app.howFound}
                        </span>
                      </div>
                    </div>
                  </div>
                  <div className="hidden md:flex flex-col items-end gap-3">
                    <span
                      className={`px-3 py-1 rounded-full text-xs font-bold border uppercase tracking-wide ${getStatusStyle(
                        app.status
                      )}`}
                    >
                      {app.status}
                    </span>
                    <button
                      onClick={(e) => handleDelete(e, app.id)}
                      className="p-2 hover:bg-red-50 hover:text-red-600 rounded-lg text-slate-400 transition-colors"
                      title="Delete"
                    >
                      <Trash2 size={18} />
                    </button>
                  </div>
                </div>
              </div>
            ))
          )}
        </div>
      </main>

      {/* Details / Edit Modal */}
      {showForm && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
          <div
            className="absolute inset-0 bg-slate-900/60 backdrop-blur-sm"
            onClick={closeForm}
          ></div>
          <div className="relative bg-white w-full max-w-xl rounded-3xl shadow-2xl overflow-hidden animate-in fade-in zoom-in duration-300">
            <div className="px-8 py-5 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
              <h2 className="font-bold text-xl text-slate-800">
                {editingId
                  ? isReadOnly
                    ? "Job Details"
                    : "Editing Application"
                  : "New Job Application"}
              </h2>
              <div className="flex items-center gap-2">
                {/* Toggle Edit Mode Button */}
                {editingId && (
                  <button
                    type="button"
                    onClick={() => setIsReadOnly(!isReadOnly)}
                    className="flex items-center gap-1 text-xs font-bold text-indigo-600 bg-indigo-50 hover:bg-indigo-100 px-3 py-1.5 rounded-full transition-colors mr-2"
                  >
                    {isReadOnly ? (
                      <>
                        <Lock size={12} /> Unlock Details
                      </>
                    ) : (
                      <>
                        <Unlock size={12} /> Editing Enabled
                      </>
                    )}
                  </button>
                )}
                <button
                  onClick={closeForm}
                  className="p-2 hover:bg-slate-200 rounded-full text-slate-500 transition-colors"
                >
                  <X size={20} />
                </button>
              </div>
            </div>

            <form
              onSubmit={handleSubmit}
              className="p-8 space-y-5 max-h-[80vh] overflow-y-auto custom-scrollbar"
            >
              <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                {/* Status is ALWAYS Editable */}
                <div className="col-span-1 md:col-span-2 bg-indigo-50 p-4 rounded-xl border border-indigo-100">
                  <label className="block text-xs font-bold text-indigo-800 uppercase mb-1.5 ml-1">
                    Current Status
                  </label>
                  <select
                    value={formData.status}
                    onChange={(e) =>
                      setFormData({ ...formData, status: e.target.value })
                    }
                    className="w-full px-4 py-2.5 bg-white border border-indigo-200 rounded-xl text-sm font-bold text-indigo-900 focus:ring-2 focus:ring-indigo-500 outline-none cursor-pointer"
                  >
                    {STATUS_OPTIONS.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>

                {/* Other Fields - Disabled if isReadOnly is true */}
                <div className="col-span-1 md:col-span-2">
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    Company Name
                  </label>
                  <input
                    required
                    disabled={isReadOnly}
                    type="text"
                    value={formData.companyName}
                    onChange={(e) =>
                      setFormData({ ...formData, companyName: e.target.value })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl outline-none transition-all ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                  />
                </div>

                <div className="col-span-1 md:col-span-2">
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    Position
                  </label>
                  <select
                    disabled={isReadOnly}
                    value={formData.position}
                    onChange={(e) =>
                      setFormData({ ...formData, position: e.target.value })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl outline-none transition-all appearance-none ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                  >
                    <option value="">Select Role</option>
                    {POSITION_OPTIONS.map((p) => (
                      <option key={p} value={p}>
                        {p}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    How Found
                  </label>
                  <select
                    disabled={isReadOnly}
                    value={formData.howFound}
                    onChange={(e) =>
                      setFormData({ ...formData, howFound: e.target.value })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl outline-none ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                  >
                    <option value="">Select Source</option>
                    {SOURCE_OPTIONS.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    Apply Method
                  </label>
                  <select
                    disabled={isReadOnly}
                    value={formData.applyThrough}
                    onChange={(e) =>
                      setFormData({ ...formData, applyThrough: e.target.value })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl outline-none ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                  >
                    <option value="">Select Method</option>
                    {APPLIED_THROUGH_OPTIONS.map((m) => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    Date Applied
                  </label>
                  <input
                    disabled={isReadOnly}
                    type="date"
                    value={formData.appliedDate}
                    onChange={(e) =>
                      setFormData({ ...formData, appliedDate: e.target.value })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl text-sm outline-none ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                  />
                </div>

                <div className="col-span-1 md:col-span-2">
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5 ml-1">
                    Notes / Links
                  </label>
                  <textarea
                    disabled={isReadOnly}
                    rows={3}
                    value={formData.jobDescription}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        jobDescription: e.target.value,
                      })
                    }
                    className={`w-full px-4 py-2.5 border rounded-xl outline-none text-sm resize-none ${
                      isReadOnly
                        ? "bg-slate-100 border-transparent text-slate-500"
                        : "bg-slate-50 border-slate-200 focus:ring-2 focus:ring-indigo-500"
                    }`}
                    placeholder="Paste the job link or write notes here..."
                  ></textarea>
                </div>
              </div>

              <div className="pt-2 flex gap-3">
                <button
                  type="submit"
                  className="flex-1 bg-indigo-600 hover:bg-indigo-700 text-white font-bold py-3.5 rounded-xl transition-all shadow-md hover:shadow-lg"
                >
                  {editingId
                    ? isReadOnly
                      ? "Update Status"
                      : "Save All Changes"
                    : "Save Application"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};

export default JobTrackerApp;
