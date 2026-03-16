const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');
const os = require('os');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());

// GET /api/files?folder=C:\path\to\folder
app.get('/api/files', (req, res) => {
  const { folder } = req.query;
  if (!folder) return res.status(400).json({ error: 'folder param required' });

  // Step 1: Verify root folder exists
  if (!fs.existsSync(folder)) {
    return res.status(404).json({ error: `Root folder not found: ${folder}` });
  }
  if (!fs.statSync(folder).isDirectory()) {
    return res.status(400).json({ error: `Path is not a directory: ${folder}` });
  }

  // Step 2: Build and open input subfolder
  const inputDir = path.join(folder, 'input');
  if (!fs.existsSync(inputDir)) {
    return res.status(404).json({ error: `'input' subfolder not found inside: ${folder}` });
  }
  if (!fs.statSync(inputDir).isDirectory()) {
    return res.status(400).json({ error: `'input' exists but is not a folder: ${inputDir}` });
  }

  // Step 3: Build and open output subfolder
  const outputDir = path.join(folder, 'output');
  if (!fs.existsSync(outputDir)) {
    return res.status(404).json({ error: `'output' subfolder not found inside: ${folder}` });
  }
  if (!fs.statSync(outputDir).isDirectory()) {
    return res.status(400).json({ error: `'output' exists but is not a folder: ${outputDir}` });
  }

  try {
    // Step 4: Scan input folder for Word docs
    const inputFiles = fs.readdirSync(inputDir).filter(f => {
      const ext = path.extname(f).toLowerCase();
      return ext === '.docx' || ext === '.doc' || ext === '.rtf';
    });

    if (inputFiles.length === 0) {
      return res.status(404).json({ error: `No .docx or .doc files found in: ${inputDir}` });
    }

    // Step 5: Scan output folder for PDFs
    const outputFiles = fs.readdirSync(outputDir).filter(f => {
      return path.extname(f).toLowerCase() === '.pdf';
    });

    if (outputFiles.length === 0) {
      return res.status(404).json({ error: `No .pdf files found in: ${outputDir}` });
    }

    // Step 6: Match by base name (without extension)
    const pairs = [];
    const unmatchedOutputs = [];

    for (const outFile of outputFiles) {
      const baseName = path.parse(outFile).name;
      const matchedInput = inputFiles.find(f => path.parse(f).name === baseName);
      if (matchedInput) {
        pairs.push({
          baseName,
          inputFile: matchedInput,
          outputFile: outFile,
          inputPath: path.join(inputDir, matchedInput),
          outputPath: path.join(outputDir, outFile),
        });
      } else {
        unmatchedOutputs.push(outFile);
      }
    }

    res.json({
      pairs,
      inputDir,
      outputDir,
      totalInput: inputFiles.length,
      totalOutput: outputFiles.length,
      unmatchedOutputs,
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// POST /api/open  { inputPath, outputPath }
// Opens PDF directly in Word (same as right-click > Open With > Word in File Explorer)
// Word auto-converts the PDF, then opens the .docx alongside it in Side by Side view
app.post('/api/open', (req, res) => {
  const { inputPath, outputPath } = req.body;

  const isWindows = process.platform === 'win32';
  const isMac = process.platform === 'darwin';

  if (isWindows) {
    // Escape backslashes for PowerShell string
    const safePdfPath = outputPath.replace(/\\/g, '\\\\');
    const safeDocxPath = inputPath.replace(/\\/g, '\\\\');

    // Write a temp .ps1 file — avoids all command-line escaping issues with paths
    const psLines = [
      '# Create Word COM instance — same engine Word uses when you open any file',
      '$word = New-Object -ComObject Word.Application',
      '$word.Visible = $true',
      '',
      '# Open PDF in Word — identical to right-click > Open With > Word in File Explorer',
      '# Word shows its built-in "Converting PDF..." dialog and opens it as an editable doc',
      `$pdfDoc = $word.Documents.Open("${safePdfPath}")`,
      'Start-Sleep -Seconds 4',
      '',
      '# Open the matching input .docx in the same Word instance',
      `$docxDoc = $word.Documents.Open("${safeDocxPath}")`,
      'Start-Sleep -Seconds 2',
      '',
      '# Activate Word built-in View > Side by Side ribbon command',
      'try {',
      '    $word.CommandBars.ExecuteMso("ViewSideBySide")',
      '} catch {',
      '    # Fallback: Arrange All windows if Side by Side fails',
      '    $word.Windows.Arrange(1)',
      '}',
    ];

    const tmpScript = path.join(os.tmpdir(), 'docreview_open.ps1');
    fs.writeFileSync(tmpScript, psLines.join('\n'), 'utf8');

    exec(
      `powershell -ExecutionPolicy Bypass -NonInteractive -File "${tmpScript}"`,
      { timeout: 30000 },
      (err, stdout, stderr) => {
        if (err) console.error('PowerShell error:', stderr || err.message);
        try { fs.unlinkSync(tmpScript); } catch (_) {}
      }
    );

    // Respond immediately — Word opens asynchronously in the background
    res.json({
      ok: true,
      message: 'Opening files in Word... The PDF will be converted automatically (this takes a few seconds). Side by Side view will activate once both are loaded.',
    });

  } else if (isMac) {
    // Force open both files with Microsoft Word on Mac
    exec(`open -a "Microsoft Word" "${outputPath}"`);
    setTimeout(() => exec(`open -a "Microsoft Word" "${inputPath}"`), 2500);
    res.json({
      ok: true,
      message: 'Files opened in Word. Use View > Side by Side in the ribbon to compare.',
    });

  } else {
    exec(`xdg-open "${outputPath}"`);
    setTimeout(() => exec(`xdg-open "${inputPath}"`), 800);
    res.json({ ok: true, message: 'Files opened.' });
  }
});

// POST /api/skip  { folder, fileName, reason }
app.post('/api/skip', async (req, res) => {
  const { folder, fileName, reason } = req.body;
  if (!folder || !fileName || !reason) {
    return res.status(400).json({ error: 'folder, fileName and reason are required' });
  }

  const reviewPath = path.join(folder, 'review.xlsx');

  try {
    const workbook = new ExcelJS.Workbook();

    if (fs.existsSync(reviewPath)) {
      await workbook.xlsx.readFile(reviewPath);
    } else {
      const ws = workbook.addWorksheet('Review');
      ws.addRow(['Title', 'Reason']);
    }

    let worksheet = workbook.getWorksheet(1) || workbook.getWorksheet('Review');

    if (worksheet.rowCount === 0) {
      worksheet.addRow(['Title', 'Reason']);
    }

    worksheet.addRow([fileName, reason]);

    await workbook.xlsx.writeFile(reviewPath);
    res.json({ ok: true, message: `Logged "${fileName}" to review.xlsx` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

const PORT = 3001;
app.listen(PORT, () => console.log(`Backend running on http://localhost:${PORT}`));





