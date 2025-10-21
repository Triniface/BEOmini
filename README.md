<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Banquet BEO — Web Replica</title>

  <!-- Simple CSS to mimic an Excel-style BEO layout -->
  <style>
    :root{
      --accent:#081E3F; /* FIU Blue from your earlier notes */
      --gold:#B6862C;
      --bg:#ffffff;
      --muted:#666;
      --table-border: #c7c7c7;
    }
    body{font-family: "Segoe UI", Roboto, Arial; background: #f6f7fb; margin:20px; color:#111;}
    .container{max-width:1100px;margin:0 auto;background:var(--bg);padding:18px;border-radius:8px;box-shadow:0 6px 18px rgba(6,20,40,0.08);}
    header{display:flex;align-items:center;gap:16px;margin-bottom:12px;}
    header h1{margin:0;font-size:20px;color:var(--accent);}
    .top-row{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px;}
    label{font-size:13px;color:var(--muted);}
    input[type="text"], input[type="number"], select {padding:8px;border:1px solid #ddd;border-radius:4px;width:100%;box-sizing:border-box;}
    .col{flex:1;min-width:160px;}
    .grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:8px;}
    .grid-2{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin-bottom:8px;}
    .section{border:1px solid #eee;padding:12px;border-radius:6px;background:#fff;margin-bottom:12px;}
    .beo-header{display:flex;justify-content:space-between;gap:8px;align-items:flex-start;}
    .beo-left{width:58%;}
    .beo-right{width:40%;text-align:right;}
    table{width:100%;border-collapse:collapse;margin-top:8px;}
    th, td{padding:8px;border:1px solid var(--table-border);font-size:14px}
    th{background: linear-gradient(180deg,#f4f6fb,#ffffff);text-align:left}
    .actions{display:flex;gap:8px;flex-wrap:wrap}
    button{padding:8px 12px;border-radius:6px;border:none;cursor:pointer;}
    .btn-primary{background:var(--accent);color:#fff}
    .btn-outline{background:#fff;border:1px solid #ddd}
    .right{text-align:right}
    .muted{color:var(--muted);font-size:13px}
    .small{font-size:13px}
    .totals{max-width:360px;margin-left:auto;margin-top:8px}
    .totals div{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px dashed #eee}
    .totals .grand{font-weight:700;font-size:18px;padding-top:12px}
    .footer-note{font-size:13px;color:var(--muted);margin-top:6px}
    .row-controls{display:flex;gap:6px}
    .nowrap{white-space:nowrap}
    @media (max-width:900px){ .grid{grid-template-columns:1fr;} .beo-right{width:100%;text-align:left} .beo-left{width:100%} }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div>
        <h1>Banquet BEO — Web Replica</h1>
        <div class="muted">Replicates your Excel layout. Choose template, edit, export.</div>
      </div>
      <div style="margin-left:auto" class="actions">
        <button class="btn-outline" onclick="resetAll()">Reset</button>
        <button class="btn-outline" onclick="downloadExcel()">Export Excel</button>
        <button class="btn-primary" onclick="exportPDF()">Export PDF</button>
      </div>
    </header>

    <!-- Template selector + event quick fields -->
    <div class="section">
      <div class="grid">
        <div>
          <label>Sheet Template</label>
          <select id="sheetSelect" onchange="loadTemplate(this.value)">
            <option value="Breakfast">Breakfast</option>
            <option value="Lunch-Dinner">Lunch-Dinner</option>
            <option value="Break">Break</option>
          </select>
        </div>

        <div>
          <label>Event Date</label>
          <input id="eventDate" type="text" placeholder="e.g., June 14, 2025">
        </div>

        <div>
          <label>Function Time</label>
          <input id="functionTime" type="text" placeholder="e.g., 8:00 AM - 10:00 AM">
        </div>
      </div>

      <!-- BEO header replicated -->
      <div class="beo-header">
        <div class="beo-left">
          <div style="display:flex;gap:12px;align-items:flex-start">
            <div style="flex:1;">
              <label>Account Name</label>
              <input id="accountName" type="text" placeholder="Account / Organization">
            </div>
            <div style="flex:1;">
              <label>Contact Name</label>
              <input id="contactName" type="text" placeholder="Contact">
            </div>
            <div style="flex:1;">
              <label>Telephone</label>
              <input id="telephone" type="text" placeholder="Phone">
            </div>
          </div>

          <div style="margin-top:8px">
            <label>Address</label>
            <input id="address" type="text" placeholder="Street, City, State, Zip">
          </div>
        </div>

        <div class="beo-right">
          <div class="small nowrap"><strong>BEO #:</strong> <span id="beoNumber">AUTO-001</span></div>
          <div class="small nowrap"><strong>Event Type:</strong> <span id="eventType">Breakfast</span></div>
          <div class="small nowrap"><strong>Pick-up / Delivery:</strong> <input id="delivery" type="text" placeholder="Delivery or On-site"></div>
        </div>
      </div>
    </div>

    <!-- Itemized banquet table -->
    <div class="section">
      <div style="display:flex;justify-content:space-between;align-items:center">
        <div>
          <strong>Banquet Bill</strong><div class="muted small">Description / Qty / Unit Price / Total</div>
        </div>
        <div class="row-controls">
          <button class="btn-outline" onclick="addRow()">+ Add Row</button>
          <button class="btn-outline" onclick="clearRows()">Clear Items</button>
        </div>
      </div>

      <table id="itemsTable" aria-label="Banquet items table">
        <thead>
          <tr>
            <th style="width:42%;">Description</th>
            <th style="width:12%;">Qty</th>
            <th style="width:18%;">Unit Price</th>
            <th style="width:18%;">Total</th>
            <th style="width:10%;"> </th>
          </tr>
        </thead>
        <tbody id="itemsBody">
          <!-- rows injected here -->
        </tbody>
      </table>

      <!-- totals controls -->
      <div style="display:flex;gap:12px;margin-top:12px;align-items:flex-start">
        <div style="flex:1;min-width:220px">
          <label>Notes / Event Instructions</label>
          <input id="notes" type="text" placeholder="Special instructions, setup notes, etc.">
          <div class="footer-note">You can type long notes; they will appear on the PDF export.</div>
        </div>

        <div class="totals">
          <div><div class="small">Subtotal</div><div class="right small" id="subtotalDisplay">$0.00</div></div>

          <div style="display:flex;gap:8px;align-items:center;margin-top:6px">
            <div style="flex:1">
              <label>Tax %</label>
              <input id="taxPercent" type="number" value="0" step="0.01" oninput="recalcAll()">
            </div>
            <div style="flex:1">
              <label>Service %</label>
              <input id="servicePercent" type="number" value="0" step="0.01" oninput="recalcAll()">
            </div>
          </div>

          <div style="margin-top:8px"><div class="small">Tax</div><div class="right small" id="taxAmount">$0.00</div></div>
          <div><div class="small">Service</div><div class="right small" id="serviceAmount">$0.00</div></div>

          <div class="grand"><div class="small">Grand Total</div><div class="right" id="grandTotalDisplay">$0.00</div></div>
        </div>
      </div>
    </div>

    <div class="section" style="display:flex;justify-content:space-between;align-items:center">
      <div class="muted small">This web replica was generated from your Excel file. Edit templates below and use export buttons to produce deliverables.</div>
      <div class="actions">
        <button class="btn-outline" onclick="prefillDemo()">Load Demo Data</button>
        <button class="btn-primary" onclick="downloadExcel()">Export Excel</button>
      </div>
    </div>
  </div>

  <!-- Libraries: SheetJS (xlsx) and html2pdf (for PDF export) via CDN -->
  <script src="https://cdn.sheetjs.com/xlsx-latest/package/dist/xlsx.full.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.9.3/html2pdf.bundle.min.js"></script>

  <script>
    /************************************************************************
     * Templates: quick representations of each sheet based on your uploaded Excel.
     * You can customize these arrays to exactly mirror the Excel rows and headings.
     ************************************************************************/
    const templates = {
      "Breakfast": {
        header:{ eventType:"Breakfast", beo:"BFAST-001" },
        items:[
          {desc:"Continental Breakfast - Per Person", qty:20, price:12.50},
          {desc:"Coffee Station (urn)", qty:1, price:45.00},
          {desc:"Assorted Pastries (tray)", qty:3, price:35.00}
        ]
      },
      "Lunch-Dinner":{
        header:{ eventType:"Lunch-Dinner", beo:"LUNCH-001" },
        items:[
          {desc:"Buffet Lunch - Per Person", qty:40, price:22.00},
          {desc:"Salad Station", qty:1, price:75.00},
          {desc:"Dessert Platter (tray)", qty:2, price:50.00}
        ]
      },
      "Break":{
        header:{ eventType:"Break", beo:"BREAK-001" },
        items:[
          {desc:"Coffee & Tea Station", qty:1, price:55.00},
          {desc:"Snack Break (per person)", qty:30, price:6.50}
        ]
      }
    };

    /************************************************************************
     * State: items list
     ************************************************************************/
    let items = []; // {desc, qty, price}

    /************************************************************************
     * Utilities: currency formatting
     ************************************************************************/
    function fmt(v){
      return (Number(v) || 0).toLocaleString(undefined,{minimumFractionDigits:2,maximumFractionDigits:2});
    }

    /************************************************************************
     * DOM helpers: row creation, render
     ************************************************************************/
    function createRow(item, idx){
      const tr = document.createElement('tr');

      const descTd = document.createElement('td');
      const descInput = document.createElement('input');
      descInput.type = 'text'; descInput.value = item.desc || '';
      descInput.oninput = (e)=>{ items[idx].desc = e.target.value; };
      descTd.appendChild(descInput);

      const qtyTd = document.createElement('td');
      const qtyInput = document.createElement('input');
      qtyInput.type='number'; qtyInput.min=0; qtyInput.step='1'; qtyInput.value = item.qty || 0;
      qtyInput.oninput = (e)=>{ items[idx].qty = Number(e.target.value || 0); recalcAll(); };
      qtyTd.appendChild(qtyInput);

      const priceTd = document.createElement('td');
      const priceInput = document.createElement('input');
      priceInput.type='number'; priceInput.min=0; priceInput.step='0.01'; priceInput.value = item.price || 0;
      priceInput.oninput = (e)=>{ items[idx].price = Number(e.target.value || 0); recalcAll(); };
      priceTd.appendChild(priceInput);

      const totalTd = document.createElement('td');
      totalTd.className = 'right';
      totalTd.innerText = '$' + fmt( (Number(item.qty||0) * Number(item.price||0)) );

      const ctrlTd = document.createElement('td');
      ctrlTd.style.textAlign = 'center';
      const delBtn = document.createElement('button');
      delBtn.className = 'btn-outline';
      delBtn.innerText = 'Remove';
      delBtn.onclick = ()=>{ items.splice(idx,1); renderTable(); };
      ctrlTd.appendChild(delBtn);

      tr.appendChild(descTd);
      tr.appendChild(qtyTd);
      tr.appendChild(priceTd);
      tr.appendChild(totalTd);
      tr.appendChild(ctrlTd);

      return tr;
    }

    function renderTable(){
      const body = document.getElementById('itemsBody');
      body.innerHTML = '';
      items.forEach((it,i)=>{
        body.appendChild(createRow(it,i));
      });
      recalcAll(); // update totals & totals cells values
    }

    function addRow(prefill){
      items.push(prefill || {desc:'', qty:0, price:0});
      renderTable();
      // focus the last row's description
      setTimeout(()=> {
        const lastDesc = document.querySelectorAll('#itemsBody input[type="text"]');
        if(lastDesc.length) lastDesc[lastDesc.length-1].focus();
      }, 30);
    }

    function clearRows(){
      if(!confirm("Clear all item rows?")) return;
      items = [];
      renderTable();
    }

    /************************************************************************
     * Calculations: subtotal, tax, service, grand total (mirrors Excel formulas)
     ************************************************************************/
    function recalcAll(){
      // compute line totals precisely using Number
      let subtotal = 0;
      items.forEach(it=>{
        const line = Number(it.qty||0) * Number(it.price||0);
        subtotal += line;
      });
      subtotal = Math.round((subtotal + Number.EPSILON) * 100) / 100; // prevent FP drift

      document.getElementById('subtotalDisplay').innerText = '$' + fmt(subtotal);

      const taxPct = Number(document.getElementById('taxPercent').value || 0) / 100;
      const svcPct = Number(document.getElementById('servicePercent').value || 0) / 100;

      const taxAmount = Math.round((subtotal * taxPct + Number.EPSILON) * 100) / 100;
      const serviceAmount = Math.round((subtotal * svcPct + Number.EPSILON) * 100) / 100;
      const grand = Math.round((subtotal + taxAmount + serviceAmount + Number.EPSILON) * 100) / 100;

      document.getElementById('taxAmount').innerText = '$' + fmt(taxAmount);
      document.getElementById('serviceAmount').innerText = '$' + fmt(serviceAmount);
      document.getElementById('grandTotalDisplay').innerText = '$' + fmt(grand);

      // update per-row totals display
      const rows = document.querySelectorAll('#itemsBody tr');
      rows.forEach((row, i) => {
        const totalCell = row.children[3];
        const val = Number(items[i].qty || 0) * Number(items[i].price || 0);
        totalCell.innerText = '$' + fmt(Math.round((val + Number.EPSILON) * 100) / 100);
      });
    }

    /************************************************************************
     * Template loader: loads the chosen sheet template into the app
     ************************************************************************/
    function loadTemplate(name){
      const t = templates[name];
      document.getElementById('eventType').innerText = (t && t.header && t.header.eventType) || name;
      document.getElementById('beoNumber').innerText = (t && t.header && t.header.beo) || 'AUTO-001';

      // clear fields
      document.getElementById('accountName').value = '';
      document.getElementById('contactName').value = '';
      document.getElementById('telephone').value = '';
      document.getElementById('address').value = '';

      // load items
      items = [];
      if(t && Array.isArray(t.items)){
        t.items.forEach(it => items.push({desc: it.desc, qty: it.qty, price: it.price}));
      }
      renderTable();
    }

    /************************************************************************
     * Demo data quick-fill
     ************************************************************************/
    function prefillDemo(){
      document.getElementById('accountName').value = "ABC Corporation";
      document.getElementById('contactName').value = "Jane Doe";
      document.getElementById('telephone').value = "555-1234";
      document.getElementById('address').value = "425 Ocean Drive, Miami Beach, FL";
      document.getElementById('eventDate').value = "October 1, 2025";
      document.getElementById('functionTime').value = "7:30 AM - 9:00 AM";
      document.getElementById('notes').value = "Setup stage left. Gluten-free options required.";
      document.getElementById('taxPercent').value = 7.0;
      document.getElementById('servicePercent').value = 20.0;

      // ensure template set
      document.getElementById('sheetSelect').value = 'Breakfast';
      loadTemplate('Breakfast');

      // add a custom row to show editable behaviour
      addRow({desc:"Breakfast Buffet - Deluxe (per person)", qty:30, price:18.50});
    }

    /************************************************************************
     * Reset app to blank
     ************************************************************************/
    function resetAll(){
      if(!confirm("Reset the BEO to blank?")) return;
      document.getElementById('accountName').value = "";
      document.getElementById('contactName').value = "";
      document.getElementById('telephone').value = "";
      document.getElementById('address').value = "";
      document.getElementById('notes').value = "";
      document.getElementById('taxPercent').value = 0;
      document.getElementById('servicePercent').value = 0;
      document.getElementById('eventDate').value = "";
      document.getElementById('functionTime').value = "";
      items = [];
      renderTable();
    }

    /************************************************************************
     * Export - Excel using SheetJS
     ************************************************************************/
    function downloadExcel(){
      // Build worksheet data: create a 2D array that mimics an Excel BEO layout
      const headerRows = [
        ["Account Name:", document.getElementById('accountName').value, "", "BEO #", document.getElementById('beoNumber').innerText],
        ["Contact Name:", document.getElementById('contactName').value, "", "Event Type", document.getElementById('eventType').innerText],
        ["Address:", document.getElementById('address').value, "", "Event Date", document.getElementById('eventDate').value],
        ["Telephone:", document.getElementById('telephone').value, "", "Function Time", document.getElementById('functionTime').value],
        []
      ];

      const tableHeader = ["Description","Qty","Unit Price","Total"];
      const tableRows = [tableHeader];
      items.forEach(it => {
        tableRows.push([it.desc, it.qty, Number(it.price), Number(it.qty||0)*Number(it.price||0)]);
      });

      const subtotalText = ["","", "Subtotal", Number((document.getElementById('subtotalDisplay').innerText.replace(/[$,]/g,''))||0)];
      const taxText = ["","", "Tax (" + Number(document.getElementById('taxPercent').value||0) + "%)", Number(document.getElementById('taxAmount').innerText.replace(/[$,]/g,''))];
      const svcText = ["","", "Service (" + Number(document.getElementById('servicePercent').value||0) + "%)", Number(document.getElementById('serviceAmount').innerText.replace(/[$,]/g,''))];
      const grandText = ["","", "Grand Total", Number(document.getElementById('grandTotalDisplay').innerText.replace(/[$,]/g,''))];

      // assemble sheet
      const ws_data = [
        ...headerRows,
        ...tableRows,
        [],
        subtotalText,
        taxText,
        svcText,
        grandText,
        [],
        ["Notes:", document.getElementById('notes').value]
      ];

      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(ws_data);
      XLSX.utils.book_append_sheet(wb, ws, "BEO");
      const wbout = XLSX.write(wb, {bookType:'xlsx', type:'array'});
      const blob = new Blob([wbout], {type:"application/octet-stream"});
      const filename = (document.getElementById('beoNumber').innerText || 'BEO') + ".xlsx";
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      link.remove();
    }

    /************************************************************************
     * Export - PDF using html2pdf
     ************************************************************************/
    function exportPDF(){
      // Prepare a minimal printable clone of the container for tidy PDF
      const container = document.querySelector('.container').cloneNode(true);

      // remove buttons from clone
      container.querySelectorAll('button').forEach(b => b.remove());

      // format the clone: ensure item table shows current values
      // replace inputs with text values
      container.querySelectorAll('input').forEach(input=>{
        const span = document.createElement('span');
        span.innerText = input.value;
        input.parentElement.replaceChild(span, input);
      });

      // replace selects
      container.querySelectorAll('select').forEach(sel=>{
        const span = document.createElement('span');
        span.innerText = sel.value;
        sel.parentElement.replaceChild(span, sel);
      });

      // small tweaks for layout
      container.style.padding = "12px";
      container.style.background = "#fff";
      container.style.width = "800px";

      const opt = {
        margin:       10,
        filename:     (document.getElementById('beoNumber').innerText || 'BEO') + '.pdf',
        image:        { type: 'jpeg', quality: 0.98 },
        html2canvas:  { scale: 2 },
        jsPDF:        { unit: 'mm', format: 'a4', orientation: 'portrait' }
      };

      html2pdf().set(opt).from(container).save();
    }

    /************************************************************************
     * Initial load
     ************************************************************************/
    (function init(){
      // default to Breakfast
      document.getElementById('sheetSelect').value = 'Breakfast';
      loadTemplate('Breakfast');
    })();

  </script>
</body>
</html>
