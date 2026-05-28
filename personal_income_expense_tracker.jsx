import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  CalendarDays,
  Download,
  PiggyBank,
  Plus,
  Trash2,
  TrendingDown,
  TrendingUp,
  Upload,
  WalletCards,
} from "lucide-react";
import * as XLSX from "xlsx";

function formatMoney(value) {
  return Number(value || 0).toLocaleString("th-TH", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function calculateTotals(records) {
  const income = records.reduce((sum, item) => sum + Number(item.income || 0), 0);
  const expense = records.reduce((sum, item) => sum + Number(item.expense || 0), 0);
  return { income, expense, balance: income - expense };
}

function buildTableRows(records) {
  let balance = 0;
  return [...records]
    .sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime() || a.id - b.id)
    .map((item) => {
      balance += Number(item.income || 0) - Number(item.expense || 0);
      return { ...item, balance };
    });
}

function escapeCsvCell(cell) {
  const quote = String.fromCharCode(34);
  return quote + String(cell ?? "").split(quote).join(quote + quote) + quote;
}

function buildExcelCsv(tableRows, totals) {
  const headers = ["วันที่", "รายการ", "รายรับ", "รายจ่าย", "คงเหลือ"];
  const rows = tableRows.map((item) => [
    item.date,
    item.item,
    item.income,
    item.expense,
    item.balance,
  ]);

  rows.push([]);
  rows.push(["สรุปรวม", "รายรับทั้งหมด", totals.income, "", ""]);
  rows.push(["สรุปรวม", "รายจ่ายทั้งหมด", "", totals.expense, ""]);
  rows.push(["สรุปรวม", "คงเหลือทั้งหมด", "", "", totals.balance]);

  const newLine = String.fromCharCode(10);
  return [headers, ...rows]
    .map((row) => row.map(escapeCsvCell).join(","))
    .join(newLine);
}

function parseNumber(value) {
  if (value === undefined || value === null || value === "") return 0;
  const cleaned = String(value).split(",").join("").split("฿").join("").trim();
  const number = Number(cleaned);
  return Number.isFinite(number) ? number : 0;
}

function excelDateToISO(value) {
  if (!value) return new Date().toISOString().slice(0, 10);

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toISOString().slice(0, 10);
  }

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) {
      const mm = String(parsed.m).padStart(2, "0");
      const dd = String(parsed.d).padStart(2, "0");
      return `${parsed.y}-${mm}-${dd}`;
    }
  }

  const text = String(value).trim();
  const directDate = new Date(text);
  if (!Number.isNaN(directDate.getTime())) return directDate.toISOString().slice(0, 10);

  const parts = text.split("/");
  if (parts.length === 3) {
    const day = parts[0].padStart(2, "0");
    const month = parts[1].padStart(2, "0");
    let year = Number(parts[2]);
    if (year > 2400) year -= 543;
    if (year > 1900 && Number(month) >= 1 && Number(month) <= 12 && Number(day) >= 1 && Number(day) <= 31) {
      return `${year}-${month}-${day}`;
    }
  }

  return new Date().toISOString().slice(0, 10);
}

function normalizeImportedRows(rows) {
  return rows
    .map((row, index) => {
      const dateValue = row["วันที่"] ?? row["date"] ?? row["Date"];
      const itemValue = row["รายการ"] ?? row["item"] ?? row["Item"] ?? row["description"] ?? row["Description"];
      const incomeValue = row["รายรับ"] ?? row["income"] ?? row["Income"];
      const expenseValue = row["รายจ่าย"] ?? row["expense"] ?? row["Expense"];

      const item = String(itemValue ?? "").trim();
      const income = parseNumber(incomeValue);
      const expense = parseNumber(expenseValue);

      if (!item || (income <= 0 && expense <= 0)) return null;
      if (item.includes("รายรับทั้งหมด") || item.includes("รายจ่ายทั้งหมด") || item.includes("คงเหลือทั้งหมด")) return null;

      return {
        id: Date.now() + index,
        date: excelDateToISO(dateValue),
        item,
        income,
        expense,
      };
    })
    .filter(Boolean);
}

function runTests() {
  const sample = [
    { id: 1, date: "2026-05-01", item: "รายรับ", income: 1000, expense: 0 },
    { id: 2, date: "2026-05-02", item: "รายจ่าย", income: 0, expense: 250 },
  ];
  const quote = String.fromCharCode(34);
  const totals = calculateTotals(sample);
  console.assert(totals.income === 1000, "total income should be 1000");
  console.assert(totals.expense === 250, "total expense should be 250");
  console.assert(totals.balance === 750, "balance should be 750");
  console.assert(buildTableRows(sample)[1].balance === 750, "running balance should be 750");
  console.assert(escapeCsvCell("a" + quote + "b") === quote + "a" + quote + quote + "b" + quote, "CSV quotes should be escaped");
  console.assert(buildExcelCsv(buildTableRows(sample), totals).includes(String.fromCharCode(10)), "CSV should contain newline");
  console.assert(parseNumber("฿1,250.50") === 1250.5, "currency text should parse correctly");
  console.assert(excelDateToISO("1/5/2569") === "2026-05-01", "Thai Buddhist year should convert correctly");
  console.assert(normalizeImportedRows([{ วันที่: "2026-05-01", รายการ: "เงินเดือน", รายรับ: "1000", รายจ่าย: "" }]).length === 1, "import row should normalize");
}

runTests();

export default function PersonalIncomeExpenseTracker() {
  const fileInputRef = useRef(null);
  const STORAGE_KEY = "personal-income-expense-records-v1";

  useEffect(() => {
    const existing = document.getElementById("fc-subject-rounded-font");

    if (!existing) {
      const link = document.createElement("link");
      link.id = "fc-subject-rounded-font";
      link.rel = "stylesheet";
      link.href = "https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap";
      document.head.appendChild(link);
    }
  }, []);

  const today = new Date().toISOString().slice(0, 10);

  const [form, setForm] = useState({
    date: today,
    item: "",
    income: "",
    expense: "",
  });

  const [records, setRecords] = useState(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (error) {
      console.error("Cannot load saved records", error);
    }

    return [
      { id: 1, date: today, item: "ยอดยกมา", income: 5000, expense: 0 },
      { id: 2, date: today, item: "ค่าอาหาร", income: 0, expense: 120 },
    ];
  });

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
    } catch (error) {
      console.error("Cannot save records", error);
    }
  }, [records]);

  const totals = useMemo(() => calculateTotals(records), [records]);
  const tableRows = useMemo(() => buildTableRows(records), [records]);

  const addRecord = () => {
    const income = Number(form.income || 0);
    const expense = Number(form.expense || 0);

    if (!form.date || !form.item.trim()) {
      window.alert("กรุณาเลือกวันที่และกรอกรายการ");
      return;
    }

    if (income <= 0 && expense <= 0) {
      window.alert("กรุณากรอกยอดรายรับหรือรายจ่าย");
      return;
    }

    setRecords((oldRecords) => [
      ...oldRecords,
      {
        id: Date.now(),
        date: form.date,
        item: form.item.trim(),
        income,
        expense,
      },
    ]);

    setForm({ date: today, item: "", income: "", expense: "" });
  };

  const deleteRecord = (id) => {
    setRecords((oldRecords) => oldRecords.filter((item) => item.id !== id));
  };

  const exportToExcel = () => {
    const csv = buildExcelCsv(tableRows, totals);
    const bom = String.fromCharCode(65279);
    const blob = new Blob([bom + csv], {
      type: "application/vnd.ms-excel;charset=utf-8;",
    });

    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `บัญชีรายรับรายจ่าย_${today}.xls`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  const openImportFile = () => {
    fileInputRef.current?.click();
  };

  const importFromExcel = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
      const importedRecords = normalizeImportedRows(rows);

      if (importedRecords.length === 0) {
        window.alert("ไม่พบข้อมูลที่นำเข้าได้ กรุณาใช้หัวตาราง: วันที่, รายการ, รายรับ, รายจ่าย");
        return;
      }

      setRecords((oldRecords) => [...oldRecords, ...importedRecords]);
      window.alert(`นำเข้าข้อมูลสำเร็จ ${importedRecords.length} รายการ`);
    } catch (error) {
      window.alert("นำเข้าไฟล์ไม่สำเร็จ กรุณาตรวจสอบว่าเป็นไฟล์ Excel หรือ CSV ที่ถูกต้อง");
      console.error(error);
    } finally {
      event.target.value = "";
    }
  };

  return (
    <div
      className="min-h-screen bg-gradient-to-br from-sky-100 via-pink-50 to-emerald-100 p-4 text-slate-700 md:p-8"
      style={{
        fontFamily:
          "'FC Subject Rounded', 'Prompt', 'Kanit', 'Noto Sans Thai', sans-serif",
        fontVariantNumeric: "tabular-nums",
      }}
    >
      <div className="mx-auto max-w-6xl">
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          onChange={importFromExcel}
          className="hidden"
        />

        <section className="mb-6 rounded-[2rem] border border-white/70 bg-white/75 p-6 shadow-xl backdrop-blur">
          <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
            <div>
              <p className="text-sm font-bold text-sky-500">ระบบบัญชีส่วนตัว</p>
              <h1 className="text-3xl font-extrabold text-slate-800 md:text-4xl">บัญชีรายรับ - รายจ่าย ออนไลน์</h1>
              <p className="mt-2 text-slate-500">บันทึกง่าย สีสดใส โค้งมน อ่านง่าย ใช้งานผ่านลิงก์ออนไลน์ได้ และบันทึกข้อมูลในเครื่องอัตโนมัติ</p>
            </div>

            <div className="rounded-3xl bg-gradient-to-r from-sky-400 to-emerald-400 px-5 py-4 text-white shadow-lg">
              <div className="flex items-center gap-2 text-sm opacity-90">
                <PiggyBank size={18} /> คงเหลือทั้งหมด
              </div>
              <div className="text-3xl font-extrabold">฿ {formatMoney(totals.balance)}</div>
            </div>
          </div>
        </section>

        <section className="mb-6 grid gap-4 md:grid-cols-3">
          <SummaryCard icon={<TrendingUp size={26} />} title="รายรับ" value={totals.income} textColor="text-sky-500" bgColor="from-sky-100 to-white" />
          <SummaryCard icon={<TrendingDown size={26} />} title="รายจ่าย" value={totals.expense} textColor="text-red-500" bgColor="from-red-100 to-white" />
          <SummaryCard icon={<WalletCards size={26} />} title="คงเหลือ" value={totals.balance} textColor="text-green-500" bgColor="from-green-100 to-white" />
        </section>

        <section className="mb-6 rounded-[2rem] border border-white/70 bg-white/80 p-5 shadow-xl backdrop-blur">
          <h2 className="mb-4 text-xl font-extrabold text-slate-800">เพิ่มรายการใหม่</h2>

          <div className="grid gap-3 md:grid-cols-5">
            <label className="rounded-3xl border border-sky-100 bg-white p-3 shadow-sm">
              <span className="mb-1 flex items-center gap-1 text-xs font-bold text-slate-500">
                <CalendarDays size={14} /> วันที่
              </span>
              <input
                type="date"
                value={form.date}
                onChange={(e) => setForm({ ...form, date: e.target.value })}
                className="w-full bg-transparent outline-none"
              />
            </label>

            <label className="rounded-3xl border border-pink-100 bg-white p-3 shadow-sm md:col-span-2">
              <span className="mb-1 block text-xs font-bold text-slate-500">รายการ</span>
              <input
                type="text"
                value={form.item}
                placeholder="เช่น เงินเดือน ค่าอาหาร ค่าน้ำมัน"
                onChange={(e) => setForm({ ...form, item: e.target.value })}
                className="w-full bg-transparent outline-none placeholder:text-slate-300"
              />
            </label>

            <label className="rounded-3xl border border-sky-100 bg-white p-3 shadow-sm">
              <span className="mb-1 block text-xs font-bold text-sky-500">รายรับ</span>
              <input
                type="number"
                min="0"
                value={form.income}
                placeholder="0.00"
                onChange={(e) => setForm({ ...form, income: e.target.value })}
                className="w-full bg-transparent font-extrabold text-sky-500 outline-none placeholder:text-sky-200"
              />
            </label>

            <label className="rounded-3xl border border-red-100 bg-white p-3 shadow-sm">
              <span className="mb-1 block text-xs font-bold text-red-500">รายจ่าย</span>
              <input
                type="number"
                min="0"
                value={form.expense}
                placeholder="0.00"
                onChange={(e) => setForm({ ...form, expense: e.target.value })}
                className="w-full bg-transparent font-extrabold text-red-500 outline-none placeholder:text-red-200"
              />
            </label>
          </div>

          <div className="mt-4 grid gap-3 md:grid-cols-3">
            <button
              type="button"
              onClick={addRecord}
              className="flex items-center justify-center gap-2 rounded-3xl bg-gradient-to-r from-sky-400 via-cyan-400 to-emerald-400 px-5 py-3 font-extrabold text-white shadow-lg transition hover:scale-[1.01]"
            >
              <Plus size={20} /> บันทึกรายการ
            </button>

            <button
              type="button"
              onClick={openImportFile}
              className="flex items-center justify-center gap-2 rounded-3xl bg-gradient-to-r from-lime-300 via-emerald-300 to-sky-300 px-5 py-3 font-extrabold text-white shadow-lg transition hover:scale-[1.01]"
            >
              <Upload size={20} /> นำเข้า Excel
            </button>

            <button
              type="button"
              onClick={exportToExcel}
              className="flex items-center justify-center gap-2 rounded-3xl bg-gradient-to-r from-amber-300 via-pink-300 to-purple-300 px-5 py-3 font-extrabold text-white shadow-lg transition hover:scale-[1.01]"
            >
              <Download size={20} /> ดาวน์โหลด Excel
            </button>
          </div>

          <p className="mt-3 text-center text-xs font-bold text-slate-400">
            ไฟล์นำเข้าควรมีหัวตาราง: วันที่, รายการ, รายรับ, รายจ่าย
          </p>
        </section>

        <section className="overflow-hidden rounded-[2rem] border border-white/70 bg-white/85 shadow-xl backdrop-blur">
          <div className="flex flex-col gap-3 bg-gradient-to-r from-sky-400 to-pink-300 p-5 text-white md:flex-row md:items-center md:justify-between">
            <div>
              <h2 className="text-xl font-extrabold">ตารางบัญชีรายรับรายจ่าย</h2>
              <p className="text-sm opacity-90">รายรับสีฟ้า รายจ่ายสีแดง คงเหลือสีเขียว</p>
            </div>

            <div className="flex flex-col gap-2 sm:flex-row">
              <button
                type="button"
                onClick={openImportFile}
                className="inline-flex items-center justify-center gap-2 rounded-2xl bg-white/90 px-4 py-2 font-extrabold text-emerald-500 shadow-md hover:bg-white"
              >
                <Upload size={18} /> นำเข้า Excel
              </button>

              <button
                type="button"
                onClick={exportToExcel}
                className="inline-flex items-center justify-center gap-2 rounded-2xl bg-white/90 px-4 py-2 font-extrabold text-pink-500 shadow-md hover:bg-white"
              >
                <Download size={18} /> ส่งออก Excel
              </button>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full min-w-[760px] text-left">
              <thead>
                <tr className="bg-slate-50 text-sm text-slate-500">
                  <th className="px-5 py-4">วันที่</th>
                  <th className="px-5 py-4">รายการ</th>
                  <th className="px-5 py-4 text-right text-sky-500">รายรับ</th>
                  <th className="px-5 py-4 text-right text-red-500">รายจ่าย</th>
                  <th className="px-5 py-4 text-right text-green-500">คงเหลือ</th>
                  <th className="px-5 py-4 text-center">ลบ</th>
                </tr>
              </thead>

              <tbody>
                {tableRows.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="px-5 py-10 text-center text-slate-400">
                      ยังไม่มีรายการบัญชี
                    </td>
                  </tr>
                ) : (
                  tableRows.map((item) => (
                    <tr key={item.id} className="border-t border-slate-100 hover:bg-sky-50/60">
                      <td className="px-5 py-4 font-bold text-slate-600">{new Date(item.date).toLocaleDateString("th-TH")}</td>
                      <td className="px-5 py-4">{item.item}</td>
                      <td className="px-5 py-4 text-right font-extrabold text-sky-500">฿ {formatMoney(item.income)}</td>
                      <td className="px-5 py-4 text-right font-extrabold text-red-500">฿ {formatMoney(item.expense)}</td>
                      <td className="px-5 py-4 text-right font-extrabold text-green-500">฿ {formatMoney(item.balance)}</td>
                      <td className="px-5 py-4 text-center">
                        <button
                          type="button"
                          onClick={() => deleteRecord(item.id)}
                          className="rounded-2xl bg-red-50 p-2 text-red-400 hover:bg-red-100"
                          aria-label="ลบรายการ"
                        >
                          <Trash2 size={18} />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </div>
  );
}

function SummaryCard({ icon, title, value, textColor, bgColor }) {
  return (
    <div className={`rounded-[2rem] border border-white/70 bg-gradient-to-br ${bgColor} p-5 shadow-lg`}>
      <div className={`mb-3 inline-flex rounded-2xl bg-white p-3 ${textColor} shadow-sm`}>{icon}</div>
      <p className="text-sm font-bold text-slate-500">{title}</p>
      <p className={`mt-1 text-2xl font-extrabold ${textColor}`}>฿ {formatMoney(value)}</p>
    </div>
  );
}
