// Export fix: robust XLSX writing
(function(){
  const $ = (q, c=document)=>c.querySelector(q);
  document.addEventListener("DOMContentLoaded", () => {
    const year = $("#year"); if(year) year.textContent = new Date().getFullYear();
    const tbody = $("#tbody");
    const addBtn = $("#addRow");
    const delBtn = $("#delRow");
    const toggleBtn = $("#toggleCategory");
    const exportBtn = $("#downloadXlsx");
    const ALLERGENS = window.COMMON_ALLERGENS || ["Dairy","Eggs","Fish","Shellfish","Tree Nuts","Peanuts","Wheat / Gluten","Soy","Sesame"];
    const COLS = 1 + ALLERGENS.length;

    let selectedRow = null;

    function selectRow(tr){
      [...tbody.querySelectorAll("tr")].forEach(r=>r.classList.remove("selected"));
      tr.classList.add("selected");
      selectedRow = tr;
    }
    function applyCellState(td, state){
      td.dataset.state = state;
      td.textContent = state ? "X" : "";
      td.style.color = state==="black" ? "#111" : state==="red" ? "#8b1c1c" : state==="blue" ? "#1b59a8" : "";
      td.style.fontWeight = state ? "800" : "";
    }
    function cycleCell(td){
      const seq = ["", "black", "red", "blue"];
      const cur = td.dataset.state || "";
      const next = seq[(seq.indexOf(cur)+1)%seq.length];
      applyCellState(td, next);
    }
    function createRow(){
      const tr = document.createElement("tr");
      tr.addEventListener("click", ()=>selectRow(tr));
      const td0 = document.createElement("td");
      td0.className = "item";
      td0.contentEditable = true;
      td0.spellcheck = false;
      td0.placeholder = "Item or Category (end with ':')";
      tr.appendChild(td0);
      for(let i=0;i<ALLERGENS.length;i++){
        const td = document.createElement("td");
        td.dataset.state = "";
        td.addEventListener("click", (e)=>{ e.stopPropagation(); cycleCell(td); });
        tr.appendChild(td);
      }
      return tr;
    }

    // seed rows
    for(let i=0;i<3;i++){ tbody.appendChild(createRow()); }

    addBtn.addEventListener("click", ()=>{ const r=createRow(); tbody.appendChild(r); selectRow(r); });
    delBtn.addEventListener("click", ()=>{ if(!selectedRow) return; selectedRow.remove(); selectedRow=null; });
    toggleBtn.addEventListener("click", ()=>{
      if(!selectedRow) return;
      const cell = selectedRow.children[0];
      const v = (cell.textContent||"").trim();
      if(!v) return;
      cell.textContent = /:\s*$/.test(v) ? v.replace(/:\s*$/, "") : (v + ":");
    });

    function safeText(node){
      // normalize to clean strings for Excel
      return String((node?.textContent||"").replace(/\s+/g," ").trim());
    }

    function exportToXlsx(){
      try{
        if(typeof XLSX === "undefined"){ alert("Export library failed to load."); return; }
        const header = ["Item / Category", ...ALLERGENS];
        const rows = [header];
        const trs = [...tbody.querySelectorAll("tr")];

        for(const tr of trs){
          // Guarantee the exact number of cells
          const cells = [...tr.children];
          if(cells.length < COLS){
            for(let i=cells.length; i<COLS; i++){
              const td = document.createElement("td");
              tr.appendChild(td);
              cells.push(td);
            }
          }
          if(cells.length > COLS){
            // ignore extras just in case
          }

          const itemText = safeText(cells[0]);
          const isCategory = /:\s*$/.test(itemText);

          const out = new Array(COLS).fill("");
          out[0] = itemText;

          if(!isCategory){
            for(let i=1;i<COLS;i++){
              const td = cells[i];
              const s = (td?.dataset?.state)||"";
              out[i] = !s ? "" : (s==="red" ? "XR" : s==="blue" ? "XB" : "XK");
            }
          } else {
            // Category row: leave allergen cells blank
            for(let i=1;i<COLS;i++) out[i] = "";
          }

          rows.push(out);
        }

        const ws = XLSX.utils.aoa_to_sheet(rows);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Menu");
        // Freeze header row
        ws["!freeze"] = { xSplit: 0, ySplit: 1 };

        const wbout = XLSX.write(wb, {bookType:"xlsx", type:"array"});
        const blob = new Blob([wbout], {type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
        const a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = "menu-allergens.xlsx";
        document.body.appendChild(a);
        a.click();
        setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); }, 0);
      }catch(err){
        console.error("Export failed:", err);
        alert("Export failed: " + (err && err.message ? err.message : String(err)));
      }
    }

    exportBtn.addEventListener("click", exportToXlsx);
  });
})();