/* Default settings for each department. The administrator creates a department from these once (Settings › Create department); everything stays editable afterwards. */
(function (root) {
  "use strict";
  const CATS7 = ["Mechanical", "Electrical", "Utility", "Process Change", "Input Shortage", "Holiday", "Others"];
  const DEPTS = {
    fin: { label: "Finishing" },
    dw: {
      label: "Dyeing & Warping",
      config: {
        kind: "dw", company: "Salek Textile Limited (Fabric Unit)", dept: "Dyeing & Warping", note: "Mill data", unit: "m", preparedBy: "",
        machines: [
          { name: "Karl Mayer Warping", group: "Warping", target: 40000, speed: 850 },
          { name: "Sucker Müller Warping", group: "Warping", target: 36000, speed: 800 },
          { name: "Karl Mayer Dyeing", group: "Dyeing", target: 40000, speed: 32 },
          { name: "Sucker Müller Dyeing", group: "Dyeing", target: 34000, speed: 28 },
        ],
        cats: CATS7,
        kpis: [
          { name: "Warping production (m)", rule: "≥", std: null, fmt: "0", kind: "auto" },
          { name: "Dyeing production (m)", rule: "≥", std: null, fmt: "0", kind: "auto" },
          { name: "Average speed – Karl Mayer Warping (m/min)", rule: "≥", std: null, fmt: "0", kind: "manual" },
          { name: "Average speed – Sucker Müller Warping (m/min)", rule: "≥", std: null, fmt: "0", kind: "manual" },
          { name: "Average speed – Karl Mayer Dyeing (m/min)", rule: "≥", std: null, fmt: "1", kind: "manual" },
          { name: "Average speed – Sucker Müller Dyeing (m/min)", rule: "≥", std: null, fmt: "1", kind: "manual" },
          { name: "Warping efficiency", rule: "≥", std: 0.8, fmt: "p1", kind: "auto" },
          { name: "Dyeing efficiency", rule: "≥", std: 0.78, fmt: "p1", kind: "auto" },
          { name: "Shade % – Indigo", rule: "≥", std: 0.95, fmt: "p1", kind: "manual" },
          { name: "Shade % – Black", rule: "≥", std: 0.95, fmt: "p1", kind: "manual" },
          { name: "Warping downtime (h)", rule: "≤", std: 248, fmt: "1", kind: "auto" },
          { name: "Dyeing downtime (h)", rule: "≤", std: 310, fmt: "1", kind: "auto" },
          { name: "Size pick-up %", rule: "≤", std: 0.12, fmt: "p1", kind: "manual" },
        ],
        infoLabels: ["No. of jobs – Sample", "No. of jobs – Bulk", "Sample length (m)", "Bulk length – Pure Indigo (m)", "Bulk length – SBIT (m)", "Bulk length – IBST (m)", "Bulk length – Black (m)", "Bulk length – RFD (m)", "Bulk length – Others (m)"],
        wasteBlocks: [
          { title: "Warping yarn waste", short: "Warping waste", mLab: "Machine", used: "Yarn used (kg)", a: "Hard waste (kg)", b: "Soft waste (kg)", totalLabel: "Warping total", std: 0.003, machines: ["Karl Mayer Warping", "Sucker Müller Warping"] },
          { title: "Slasher dyeing waste", short: "Dyeing waste", mLab: "Machine", used: "Yarn input (kg)", a: "Start/end waste (kg)", b: "Hard waste / lappings (kg)", totalLabel: "Slasher total", std: 0.01, machines: ["Karl Mayer Dyeing", "Sucker Müller Dyeing"] },
        ],
        rejBlocks: [
          { title: "Warping rejection", short: "Warping rejection", std: 0.001, machines: ["Karl Mayer Warping", "Sucker Müller Warping"], faults: ["Broken / missing ends", "Crossed ends", "Uneven tension", "Lapping", "Wrong count / mixed yarn", "Others"] },
          { title: "Dyeing rejection", short: "Dyeing rejection", std: 0.005, machines: ["Karl Mayer Dyeing", "Sucker Müller Dyeing"], faults: ["Shade variation", "Patta / streaks", "Stain / spot", "Uneven sizing", "Broken ends", "Others"] },
        ],
        chems: [
          { name: "Indigo (Solid)", std: 2.8 }, { name: "Indigo (Liquid)", std: 6 }, { name: "Sulphur Black (Solid)", std: 0.6 }, { name: "Sulphur Black (Liquid)", std: 1.2 },
          { name: "Olive", std: 0.15 }, { name: "Brown", std: 0.12 }, { name: "Caustic Soda", std: 4.6 }, { name: "Hydrose", std: 4.1 }, { name: "Wetting Agent", std: 0.37 },
          { name: "Sequestering Agent", std: 0.27 }, { name: "Acetic Acid", std: 0.25 }, { name: "Peroxide", std: 0.3 }, { name: "Modified Starch", std: 20.1 }, { name: "PVA", std: 3.7 }, { name: "Size Wax / Softener", std: 1.1 },
        ],
        chemHeads: ["Indigo (Solid)", "Indigo (Liquid)", "Black (Solid)", "Black (Liquid)", "Olive", "Brown", "Other chemicals"],
        yearly: [],
      },
    },
    wv: {
      label: "Weaving",
      config: {
        kind: "std", company: "Salek Textile Limited (Fabric Unit)", dept: "Weaving", note: "Mill data", unit: "yds", preparedBy: "", targetMonthly: false, sample: false,
        machines: [{ name: "Shed-1", target: 20000 }, { name: "Shed-2", target: 17500 }],
        cats: CATS7,
        kpis: [
          { name: "Production achievement", rule: "≥", std: 1, fmt: "p1", kind: "auto" },
          { name: "Run-time efficiency", rule: "≥", std: 0.8, fmt: "p1", kind: "auto" },
          { name: "Downtime (all causes)", rule: "≤", std: 0.2, fmt: "p1", kind: "auto" },
          { name: "Average loom speed (rpm)", rule: "≥", std: 750, fmt: "0", kind: "manual" },
          { name: "Warp CMPX", rule: "≤", std: 3, fmt: "1", kind: "manual" },
          { name: "Weft CMPX", rule: "≤", std: 4, fmt: "1", kind: "manual" },
          { name: "Grey fabric A-grade", rule: "≥", std: 0.95, fmt: "p1", kind: "manual" },
        ],
        wasteBlocks: [
          { title: "Warp yarn waste", short: "Warp waste", mLab: "Shed", used: "Warp yarn used (kg)", a: "Beam-end waste (kg)", b: "Gaiting / knotting waste (kg)", totalLabel: "Warp total", std: 0.005, machines: ["Shed-1", "Shed-2"] },
          { title: "Weft yarn waste", short: "Weft waste", mLab: "Shed", used: "Weft yarn used (kg)", a: "Hard waste (kg)", b: "Selvedge / cut-end waste (kg)", totalLabel: "Weft total", std: 0.015, machines: ["Shed-1", "Shed-2"] },
        ],
        rejBlocks: [
          { title: "Grey fabric rejection", short: "Rejection", std: 0.01, machines: ["Shed-1", "Shed-2"], faults: ["Broken end / warp missing", "Broken pick / weft missing", "Starting mark", "Float", "Thick / thin place", "Reed mark", "Oil / stain", "Others"] },
        ],
        spares: true, spareCurrency: "BDT",
        spareItems: [
          { item: "Heald wires", cat: "Healds & Drop wires", unit: "pcs", price: 18 }, { item: "Drop wires", cat: "Healds & Drop wires", unit: "pcs", price: 9 },
          { item: "Reed", cat: "Reeds", unit: "pcs", price: 14500 }, { item: "Temple rings", cat: "Temples", unit: "pcs", price: 210 },
          { item: "Relay nozzles", cat: "Nozzles", unit: "pcs", price: 380 }, { item: "Main nozzle", cat: "Nozzles", unit: "pcs", price: 4200 },
          { item: "Weft cutter blades", cat: "Cutters", unit: "pcs", price: 260 }, { item: "Timing belts", cat: "Belts & Bearings", unit: "pcs", price: 2900 },
          { item: "Bearings", cat: "Belts & Bearings", unit: "pcs", price: 650 }, { item: "Miscellaneous (lot)", cat: "Others", unit: "lot", price: 0 },
        ],
        yearly: [],
      },
    },
  };
  if (typeof module !== "undefined" && module.exports) module.exports = DEPTS; else root.FinDepts = DEPTS;
})(typeof window !== "undefined" ? window : globalThis);
