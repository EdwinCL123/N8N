const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

function out(obj) {
  process.stdout.write(JSON.stringify(obj, null, 2));
}

function sanitizeFileName(name) {
  return String(name || 'documento')
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
    .replace(/\s+/g, ' ')
    .trim();
}

async function exists(p) {
  try {
    await fs.promises.access(p, fs.constants.F_OK);
    return true;
  } catch {
    return false;
  }
}

async function waitForFirstVisible(page, selectors, timeout = 15000) {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    for (const s of selectors) {
      const locator = page.locator(s).first();
      try {
        if (await locator.isVisible()) return locator;
      } catch {}
    }
    await page.waitForTimeout(300);
  }
  return null;
}

async function clickIfVisible(page, selectors, timeout = 5000) {
  const locator = await waitForFirstVisible(page, selectors, timeout);
  if (!locator) return false;
  await locator.click();
  return true;
}

(async () => {
  const cufe = '0B370A328D2DF4FD8FA3D04C048845F0B91C4FD70DAC14A958AE46B589E76036EE84662611B16F6430CFA2A8297BDD08';
  const downloadDir = (process.argv[3] || 'C:\\Users\\Usuario\\.n8n-files\\facturas\\dian_descargas').trim();
  const headless = (process.argv[4] || 'true').toLowerCase() !== 'false';

  if (!cufe) {
    out({
      ok: false,
      error: 'Debes enviar el CUFE como primer argumento.'
    });
    process.exit(1);
  }

  await fs.promises.mkdir(downloadDir, { recursive: true });

  const browser = await chromium.launch({
    headless,
  });

  const context = await browser.newContext({
    acceptDownloads: true,
    locale: 'es-CO',
  });

  const page = await context.newPage();

  try {
    const url = 'https://catalogo-vpfe.dian.gov.co/User/SearchDocument';
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 60000 });
    await page.waitForTimeout(10000);

    const input = await waitForFirstVisible(page, [
    'input[placeholder*="CUFE" i]',
    'input[aria-label*="CUFE" i]',
    'input[name*="cufe" i]',
    'input[id*="cufe" i]',
    'xpath=//label[contains(translate(normalize-space(.),"abcdefghijklmnopqrstuvwxyzáéíóú","ABCDEFGHIJKLMNOPQRSTUVWXYZÁÉÍÓÚ"),"CUFE")]/following::input[1]',
    'xpath=//input[@type="text"]'
    ], 20000);

    if (!input) {
    throw new Error('No encontré el campo de entrada de CUFE/UUID en la página de DIAN.');
    }

    await input.fill(cufe);
    await page.waitForTimeout(10000);

    const clickedBuscar = await clickIfVisible(page, [
    'button:has-text("Buscar")',
    'input[type="submit"][value*="Buscar" i]',
    'xpath=//button[contains(normalize-space(.),"Buscar")]',
    'xpath=//input[contains(@value,"Buscar")]'
    ], 15000);

    if (!clickedBuscar) {
      throw new Error('No encontré el botón Buscar en la página de DIAN.');
    }

    await page.waitForLoadState('domcontentloaded');
    await page.waitForTimeout(4000);

    // Detectar mensajes comunes de no encontrado / error
    const bodyText = await page.locator('body').innerText().catch(() => '');
    const lowerText = bodyText.toLowerCase();

    if (
      lowerText.includes('no se encontraron resultados') ||
      lowerText.includes('documento no encontrado') ||
      lowerText.includes('no existe') ||
      lowerText.includes('sin resultados')
    ) {
      out({
        ok: false,
        cufe,
        status: 'NO_ENCONTRADO',
        error: 'La DIAN no devolvió resultados para ese CUFE.'
      });
      await browser.close();
      return;
    }

    // Intentar abrir visor / representación gráfica / detalle / pdf
    const openedViewer =
      await clickIfVisible(page, [
        'a:has-text("Representación gráfica")',
        'button:has-text("Representación gráfica")',
        'a:has-text("Representacion grafica")',
        'button:has-text("Representacion grafica")',
        'a:has-text("Ver documento")',
        'button:has-text("Ver documento")',
        'a:has-text("Detalle")',
        'button:has-text("Detalle")',
        'a:has-text("PDF")',
        'button:has-text("PDF")'
      ], 10000);

    if (openedViewer) {
      await page.waitForLoadState('domcontentloaded').catch(() => {});
      await page.waitForTimeout(3000);
    }

    // 1) Intentar descarga directa
    let savedPath = null;

    try {
      const downloadPromise = page.waitForEvent('download', { timeout: 8000 });
      const clickedDownload = await clickIfVisible(page, [
        'a:has-text("Descargar")',
        'button:has-text("Descargar")',
        'a:has-text("PDF")',
        'button:has-text("PDF")',
        'a[download]',
      ], 3000);

      if (clickedDownload) {
        const download = await downloadPromise;
        const suggested = download.suggestedFilename() || `${sanitizeFileName(cufe)}.pdf`;
        savedPath = path.join(downloadDir, suggested.toLowerCase().endsWith('.pdf') ? suggested : `${suggested}.pdf`);
        await download.saveAs(savedPath);
      }
    } catch {}

    // 2) Si no descargó, intentar imprimir la página actual como PDF
    if (!savedPath) {
      const pdfName = `${sanitizeFileName(cufe)}.pdf`;
      savedPath = path.join(downloadDir, pdfName);
      await page.pdf({
        path: savedPath,
        format: 'A4',
        printBackground: true,
        margin: { top: '10mm', right: '10mm', bottom: '10mm', left: '10mm' }
      });
    }

    const finalExists = savedPath ? await exists(savedPath) : false;

    if (!finalExists) {
      throw new Error('No se pudo guardar el PDF final.');
    }

    out({
      ok: true,
      cufe,
      status: 'DESCARGADO',
      pdf_path: savedPath,
      page_url: page.url()
    });

    await browser.close();
  } catch (error) {
    out({
      ok: false,
      cufe,
      status: 'ERROR',
      error: error.message
    });
    await browser.close();
    process.exit(1);
  }
})();