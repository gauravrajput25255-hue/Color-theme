import React, { useState, useEffect } from 'react';
import { Plus, Trash2, Download, ChevronDown, Palette, Loader2 } from 'lucide-react';

// --- Constants ---
const CATEGORIES = [
  { name: 'Blue', color: '#3B82F6' },
  { name: 'Teal', color: '#14B8A6' },
  { name: 'Mint', color: '#6EE7B7' },
  { name: 'Green', color: '#22C55E' },
  { name: 'Sage', color: '#A3B18A' },
  { name: 'Yellow', color: '#EAB308' },
  { name: 'Beige', color: '#E5D0AC' },
  { name: 'Brown', color: '#854D0E' },
  { name: 'Orange', color: '#F97316' },
  { name: 'Peach', color: '#FDBA74' },
  { name: 'Red', color: '#EF4444' },
  { name: 'Maroon', color: '#7F1D1D' },
  { name: 'Pink', color: '#EC4899' },
  { name: 'Purple', color: '#A855F7' },
  { name: 'Navy', color: '#1E3A8A' },
  { name: 'Black', color: '#000000' },
  { name: 'Grey', color: '#6B7280' },
  { name: 'White', color: '#FFFFFF' },
];

export default function App() {
  const [libLoaded, setLibLoaded] = useState(false);
  
  // Create 18 rows by default
  const [rows, setRows] = useState(() =>
    CATEGORIES.map((cat, index) => ({
      id: index + 1,
      category: cat,
      shades: Array(5).fill(cat.color) // Same primary color in all 5 shade columns
    }))
  );

  const [openCategoryRowId, setOpenCategoryRowId] = useState(null);

  // Load the XLSX library with style support dynamically from CDN
  useEffect(() => {
    const script = document.createElement('script');
    // Using xlsx-js-style to ensure colors are actually exported
    script.src = "https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js";
    script.async = true;
    script.onload = () => setLibLoaded(true);
    document.body.appendChild(script);
    return () => {
      document.body.removeChild(script);
    };
  }, []);

  // Add row
  const addRow = () => {
    const newId = rows.length ? Math.max(...rows.map(r => r.id)) + 1 : 1;
    setRows([...rows, { id: newId, category: null, shades: Array(5).fill('#ffffff') }]);
  };

  // Delete row
  const deleteRow = (id) => {
    setRows(rows.filter(r => r.id !== id));
  };

  // Category select
  const handleCategorySelect = (rowId, category) => {
    setRows(rows.map(row =>
      row.id === rowId
        ? { ...row, category, shades: Array(5).fill(category.color) }
        : row
    ));
    setOpenCategoryRowId(null);
  };

  // Update shade
  const updateShade = (rowId, index, color) => {
    setRows(rows.map(row => {
      if (row.id === rowId) {
        const newShades = [...row.shades];
        newShades[index] = color;
        return { ...row, shades: newShades };
      }
      return row;
    }));
  };

  // Helper for text contrast
  const getContrastColor = (hexColor) => {
    if (!hexColor) return '000000';
    const r = parseInt(hexColor.substr(1, 2), 16);
    const g = parseInt(hexColor.substr(3, 2), 16);
    const b = parseInt(hexColor.substr(5, 2), 16);
    const yiq = ((r * 299) + (g * 587) + (b * 114)) / 1000;
    return (yiq >= 128) ? '000000' : 'FFFFFF';
  };

  // EXPORT XLSX with REAL color cells
  const exportXLSX = () => {
    if (!window.XLSX) {
      alert("Library is still loading, please wait a moment.");
      return;
    }

    const XLSX = window.XLSX;
    const wb = XLSX.utils.book_new();

    const header = ["Category", "Category Hex", "Deep Tone", "Dark Tone", "Base Tone", "Light Tone", "Soft Tone"];
    const sheetData = [header];

    rows.forEach((row) => {
      sheetData.push([
        row.category?.name || "",
        row.category?.color || "",
        row.shades[0],
        row.shades[1],
        row.shades[2],
        row.shades[3],
        row.shades[4]
      ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(sheetData);

    // Widths
    ws['!cols'] = [
      { wch: 15 }, // Category
      { wch: 12 }, // Hex
      { wch: 12 }, // Shades...
      { wch: 12 },
      { wch: 12 },
      { wch: 12 },
      { wch: 12 },
    ];

    // APPLY BACKGROUND COLOR TO SHADE COLUMNS
    rows.forEach((row, r) => {
      // Style Category Hex (Column B)
      if (row.category?.color) {
        const catHex = row.category.color.replace("#", "");
        const catCellAddr = XLSX.utils.encode_cell({ r: r + 1, c: 1 });
        if (!ws[catCellAddr]) ws[catCellAddr] = { v: row.category.color, t: 's' };
        ws[catCellAddr].s = {
          fill: { patternType: "solid", fgColor: { rgb: catHex } },
          font: { color: { rgb: getContrastColor(row.category.color) } },
          alignment: { horizontal: "center" }
        };
      }

      // Style Shade Columns
      row.shades.forEach((shade, i) => {
        const cellAddress = XLSX.utils.encode_cell({ r: r + 1, c: i + 2 }); // C to G
        const hex = shade.replace("#", "");
        
        if (!ws[cellAddress]) ws[cellAddress] = { v: shade, t: 's' };
        ws[cellAddress].s = {
          fill: {
            patternType: "solid",
            fgColor: { rgb: hex }
          },
          font: {
            color: { rgb: getContrastColor(shade) }
          },
          alignment: { horizontal: "center" },
          border: {
            top: { style: "thin", color: { auto: 1 } },
            bottom: { style: "thin", color: { auto: 1 } },
            left: { style: "thin", color: { auto: 1 } },
            right: { style: "thin", color: { auto: 1 } }
          }
        };
      });
    });

    // Style Header
    header.forEach((_, i) => {
      const cellAddress = XLSX.utils.encode_cell({ r: 0, c: i });
      if (ws[cellAddress]) {
        ws[cellAddress].s = {
          font: { bold: true, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: "444444" } },
          alignment: { horizontal: "center" }
        };
      }
    });

    XLSX.utils.book_append_sheet(wb, ws, "Palette");
    XLSX.writeFile(wb, "color_palette_sheet.xlsx");
  };

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8">

      {/* HEADER */}
      <div className="max-w-6xl mx-auto mb-6 text-left">
        <h1 className="text-3xl font-bold flex items-center gap-2 text-slate-900">
          <Palette className="w-8 h-8 text-blue-600" />
          Organizational Color Theme Selection Panel
        </h1>
        <p className="text-slate-500 mt-1 text-[15px]">
          Share the exported XLSX with the Power BI team after finalizing the shades.
        </p>
      </div>

      {/* ACTION BUTTONS */}
      <div className="max-w-6xl mx-auto mb-4 flex justify-end gap-3">
        <button 
          onClick={addRow}
          className="px-4 py-2 bg-blue-600 text-white rounded-lg flex items-center gap-2"
        >
          <Plus size={18} /> Add Row
        </button>

        <button 
          onClick={exportXLSX}
          disabled={!libLoaded}
          className="px-4 py-2 bg-white border border-slate-300 rounded-lg flex items-center gap-2 disabled:opacity-50"
        >
          {libLoaded ? <Download size={18} /> : <Loader2 size={18} className="animate-spin" />}
          Export XLSX
        </button>
      </div>

      {/* MAIN TABLE */}
      <div className="max-w-6xl mx-auto bg-white rounded-xl shadow-lg border border-slate-200">

        {/* Table Header */}
        <div className="grid grid-cols-12 bg-slate-100 p-3 border-b font-semibold text-sm text-slate-600">
          <div className="col-span-3 pl-4">Category</div>
          <div className="col-span-8 grid grid-cols-5 text-center">
            <div>Deep Tone</div>
            <div>Dark Tone</div>
            <div>Base Tone</div>
            <div>Light Tone</div>
            <div>Soft Tone</div>
          </div>
          <div></div>
        </div>

        {/* ROWS */}
        <div className="divide-y">
          {rows.map((row) => (
            <div key={row.id} className="grid grid-cols-12 gap-1 p-3">

              {/* Category Dropdown */}
              <div className="col-span-3 relative px-2">
                <button
                  onClick={() =>
                    setOpenCategoryRowId(
                      openCategoryRowId === row.id ? null : row.id
                    )
                  }
                  className="w-full flex justify-between items-center px-3 py-2 border rounded-md bg-white"
                >
                  <div className="flex items-center gap-3">
                    {row.category && (
                      <div
                        className="w-4 h-4 rounded-full border"
                        style={{ backgroundColor: row.category.color }}
                      />
                    )}
                    {row.category?.name || "Select Category"}
                  </div>
                  <ChevronDown size={16} />
                </button>

                {/* Dropdown menu */}
                {openCategoryRowId === row.id && (
                  <>
                    <div className="absolute w-64 bg-white border rounded-xl shadow-xl z-50 mt-1 max-h-64 overflow-auto">
                      {CATEGORIES.map((cat) => (
                        <button
                          key={cat.name}
                          onClick={() => handleCategorySelect(row.id, cat)}
                          className="flex items-center gap-3 px-3 py-2 hover:bg-slate-100 w-full"
                        >
                          <div
                            className="w-6 h-6 rounded-full border"
                            style={{ backgroundColor: cat.color }}
                          />
                          {cat.name}
                        </button>
                      ))}
                    </div>
                    <div
                      className="fixed inset-0 z-40"
                      onClick={() => setOpenCategoryRowId(null)}
                    />
                  </>
                )}
              </div>

              {/* Shade Columns */}
              <div className="col-span-8 grid grid-cols-5 gap-2">
                {row.shades.map((shade, index) => (
                  <div key={index} className="relative group">
                    <input
                      type="color"
                      value={shade}
                      onChange={(e) =>
                        updateShade(row.id, index, e.target.value)
                      }
                      className="absolute inset-0 opacity-0 cursor-pointer"
                    />
                    <div
                      className="w-full h-10 rounded-md border shadow-sm"
                      style={{ backgroundColor: shade }}
                    />
                  </div>
                ))}
              </div>

              {/* Delete Row */}
              <div className="col-span-1 flex justify-center">
                <button
                  onClick={() => deleteRow(row.id)}
                  className="p-2 hover:bg-red-50 rounded-full"
                >
                  <Trash2 size={18} className="text-red-600" />
                </button>
              </div>

            </div>
          ))}
        </div>

      </div>
    </div>
  );
}