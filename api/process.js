const { parse } = require('node-html-parser');
const XLSX = require('xlsx');

module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-License-Key');

  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { html, format = 'csv', tableIndex = 0, delimiter = ',', includeHeaders = true } = req.body;

    if (!html) {
      return res.status(400).json({ error: 'HTML content is required' });
    }

    // Parse HTML
    const root = parse(html);
    const tables = root.querySelectorAll('table');

    if (tables.length === 0) {
      return res.status(400).json({ error: 'No tables found in HTML' });
    }

    if (tableIndex >= tables.length) {
      return res.status(400).json({
        error: `Table index ${tableIndex} out of range. Found ${tables.length} tables.`
      });
    }

    // Extract all tables data
    const allTablesData = tables.map((table, idx) => {
      const rows = table.querySelectorAll('tr');
      const data = [];

      rows.forEach(row => {
        const cells = row.querySelectorAll('td, th');
        const rowData = cells.map(cell => {
          let text = cell.text.trim();
          // Escape special CSV characters
          if (text.includes(delimiter) || text.includes('"') || text.includes('\n')) {
            text = '"' + text.replace(/"/g, '""') + '"';
          }
          return text;
        });
        if (rowData.length > 0) data.push(rowData);
      });

      return { index: idx, rows: data.length, data };
    });

    // Get requested table
    const selectedTable = allTablesData[tableIndex];

    if (format === 'json') {
      // Return as structured JSON
      const headers = includeHeaders && selectedTable.data.length > 0 ? selectedTable.data[0] : [];
      const rows = includeHeaders && selectedTable.data.length > 1
        ? selectedTable.data.slice(1)
        : selectedTable.data;

      const jsonData = rows.map(row => {
        const obj = {};
        headers.forEach((header, i) => {
          const key = header.replace(/"/g, '').trim() || `col${i}`;
          obj[key] = row[i] || '';
        });
        return obj;
      });

      return res.status(200).json({
        success: true,
        tablesFound: tables.length,
        selectedTable: tableIndex,
        headers: headers.map(h => h.replace(/"/g, '').trim()),
        rowCount: rows.length,
        data: jsonData,
        allTables: allTablesData.map(t => ({ index: t.index, rows: t.rows }))
      });
    }

    if (format === 'xlsx') {
      // Generate Excel file
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(selectedTable.data);
      XLSX.utils.book_append_sheet(wb, ws, 'Table Data');

      const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="table-export.xlsx"');
      return res.status(200).send(buf);
    }

    // Default: CSV format
    const csvContent = selectedTable.data.map(row => row.join(delimiter)).join('\n');

    if (format === 'csv-download') {
      res.setHeader('Content-Type', 'text/csv');
      res.setHeader('Content-Disposition', 'attachment; filename="table-export.csv"');
      return res.status(200).send(csvContent);
    }

    // CSV as response
    return res.status(200).json({
      success: true,
      tablesFound: tables.length,
      selectedTable: tableIndex,
      delimiter,
      rowCount: selectedTable.data.length,
      csv: csvContent,
      allTables: allTablesData.map(t => ({ index: t.index, rows: t.rows }))
    });

  } catch (error) {
    console.error('[DEBUG] Process error:', error.message);
    return res.status(500).json({
      error: 'Processing failed',
      details: error.message
    });
  }
};
