const fs = require('fs'), path = require('path');
const out = process.argv[2];
const D = require('docx'), PptxGenJS = require('pptxgenjs'), XLSX = require('xlsx'), { PDFDocument, StandardFonts, rgb } = require('pdf-lib');
(async () => {
  // DOCX
  const png = require('./mkpng')(96, 64, (x, y) => [40 + x * 2, 120 + y, 200 - x]);
  const doc = new D.Document({ sections: [{ children: [
    new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun('Monthly Report')] }),
    new D.Paragraph({ children: [new D.TextRun('This is a '), new D.TextRun({ text: 'bold', bold: true }), new D.TextRun(' word and an '), new D.TextRun({ text: 'italic', italics: true }), new D.TextRun(' one, plus '), new D.TextRun({ text: 'red text', color: 'C00000' }), new D.TextRun('.')] }),
    new D.Paragraph({ text: 'First bullet point', bullet: { level: 0 } }),
    new D.Paragraph({ text: 'Second bullet point', bullet: { level: 0 } }),
    new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.TextRun('Centered line with picture: '), new D.ImageRun({ type: 'png', data: png, transformation: { width: 48, height: 32 } })] }),
    new D.Table({ rows: [
      new D.TableRow({ children: ['Item', 'Qty', 'Price'].map((t) => new D.TableCell({ children: [new D.Paragraph({ children: [new D.TextRun({ text: t, bold: true })] })] })) }),
      new D.TableRow({ children: ['Apples', '3', '120'].map((t) => new D.TableCell({ children: [new D.Paragraph(t)] })) }),
      new D.TableRow({ children: ['Mangoes', '5', '250'].map((t) => new D.TableCell({ children: [new D.Paragraph(t)] })) }),
    ] }),
    new D.Paragraph({ children: [new D.TextRun('বাংলা লেখা ও हिंदी पाठ — Unicode test.')] }),
  ] }] });
  fs.writeFileSync(path.join(out, 'report.docx'), await D.Packer.toBuffer(doc));

  // XLSX with formulas
  const ws = XLSX.utils.aoa_to_sheet([['Item', 'Qty', 'Price', 'Total'], ['Apples', 3, 40], ['Mangoes', 5, 50], ['Bananas', 12, 5]]);
  for (const r of [2, 3, 4]) ws['D' + r] = { t: 'n', f: `B${r}*C${r}`, v: ws['B' + r].v * ws['C' + r].v };
  ws['C6'] = { t: 's', v: 'Grand total' };
  ws['D6'] = { t: 'n', f: 'SUM(D2:D4)', v: 120 + 250 + 60 };
  ws['!ref'] = 'A1:D6';
  ws['!cols'] = [{ wch: 14 }, { wch: 8 }, { wch: 8 }, { wch: 12 }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Shopping');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Name', 'Marks'], ['Asha', 88], ['Ravi', 92]]), 'Marks');
  XLSX.writeFile(wb, path.join(out, 'budget.xlsx'));

  // PPTX
  const pptx = new PptxGenJS(); pptx.layout = 'LAYOUT_16x9';
  let s = pptx.addSlide(); s.background = { color: '1F3864' };
  s.addText('Project Update', { x: 0.5, y: 1.6, w: 9, h: 1.2, fontSize: 40, bold: true, color: 'FFFFFF', align: 'center' });
  s.addText('December 2026', { x: 0.5, y: 2.8, w: 9, h: 0.6, fontSize: 20, color: 'BDD7EE', align: 'center' });
  s = pptx.addSlide();
  s.addText('Highlights', { x: 0.5, y: 0.3, w: 9, h: 0.8, fontSize: 30, bold: true, color: '1F3864' });
  s.addText([{ text: 'No ads anywhere', options: { bullet: true } }, { text: 'Works offline', options: { bullet: true } }, { text: 'Edit text on slides', options: { bullet: true } }], { x: 0.6, y: 1.3, w: 5, h: 2.5, fontSize: 20, color: '333333' });
  s.addShape(pptx.ShapeType.ellipse, { x: 6.5, y: 1.4, w: 2.4, h: 2.4, fill: { color: 'F4B183' } });
  s.addShape(pptx.ShapeType.rect, { x: 6.2, y: 4.2, w: 3, h: 0.8, fill: { color: '70AD47' }, line: { color: '385723', width: 2 } });
  s = pptx.addSlide();
  s.addText('Sales table', { x: 0.5, y: 0.3, w: 9, h: 0.8, fontSize: 28, bold: true });
  s.addTable([[{ text: 'Region', options: { bold: true, fill: { color: '4472C4' }, color: 'FFFFFF' } }, { text: 'Q4', options: { bold: true, fill: { color: '4472C4' }, color: 'FFFFFF' } }], ['North', '120'], ['South', '95']], { x: 1, y: 1.4, w: 6, colW: [3, 3], fontSize: 16, border: { type: 'solid', color: '999999', pt: 1 } });
  await pptx.writeFile({ fileName: path.join(out, 'slides.pptx') });

  // PDF (3 pages)
  const pdf = await PDFDocument.create(); const f = await pdf.embedFont(StandardFonts.Helvetica); const fb = await pdf.embedFont(StandardFonts.HelveticaBold);
  for (let i = 1; i <= 3; i++) {
    const p = pdf.addPage([595, 842]);
    p.drawText(`Chapter ${i}`, { x: 60, y: 760, size: 28, font: fb, color: rgb(0.1, 0.2, 0.5) });
    for (let l = 0; l < 25; l++) p.drawText(`Line ${l + 1}: The quick brown fox jumps over the lazy dog. ${i === 2 && l === 10 ? 'SECRET word here.' : ''}`, { x: 60, y: 710 - l * 24, size: 12, font: f });
  }
  fs.writeFileSync(path.join(out, 'book.pdf'), await pdf.save());
  fs.writeFileSync(path.join(out, 'notes.txt'), 'Hello from DocPocket!\nSecond line.\nবাংলা\n');
  fs.writeFileSync(path.join(out, 'data.csv'), 'name,age,city\nAsha,24,Kolkata\nRavi,31,Delhi\n');
  console.log(fs.readdirSync(out));
})();
