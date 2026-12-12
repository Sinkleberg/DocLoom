
import { fileURLToPath } from 'node:url';
import { test, expect } from '@playwright/test';
import AxeBuilder from '@axe-core/playwright';
import { zipSync, strToU8 } from 'fflate';
import { openApp, offTargetRequests } from './helpers.mjs';

for (const sample of [
  { lang: 'en', dir: 'ltr', ext: 'xlsx', title: 'Choose a worksheet', label: 'Worksheet', next: 'Continue', tabs: ['Summary', 'Transactions'] },
  { lang: 'fa', dir: 'rtl', ext: 'xls', title: 'انتخاب برگهٔ اکسل', label: 'برگه', next: 'ادامه', tabs: ['خلاصه', 'تراکنش‌ها'] },
]) {
  test(`choose the transaction worksheet by keyboard (${sample.lang}, ${sample.ext})`, async ({ page, baseURL }, info) => {
    await page.route(/^https?:/, (route) => route.request().url().startsWith(baseURL + '/') ? route.continue() : route.abort());
    const { errors, requests } = await openApp(page);
    const html = page.locator('html');
    if (await html.getAttribute('lang') !== sample.lang) await page.locator('#langToggle').click();
    await expect(html).toHaveAttribute('dir', sample.dir);

    const path = fileURLToPath(new URL(`../fixtures/grouped-statement.${sample.ext}`, import.meta.url));
    const upload = () => page.setInputFiles('#file', path);
    const doc = page.locator('#preview');
    const original = await doc.innerHTML();
    await page.locator('#title').focus();
    await upload();

    const modal = page.getByRole('dialog', { name: sample.title });
    const sheet = modal.getByRole('combobox', { name: sample.label, exact: true });
    await expect(sheet).toBeFocused();
    await expect(sheet.getByRole('option')).toHaveText(sample.tabs);
    await expect(doc.locator('table.stmt')).toHaveCount(0);
    await page.keyboard.press('Escape');
    await expect(modal).toHaveCount(0);
    await expect(page.locator('#title')).toBeFocused();
    expect(await doc.innerHTML()).toBe(original);

    await upload();
    await expect(sheet).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await expect(sheet).toHaveValue('1');
    await modal.screenshot({ path: info.outputPath('selected-worksheet.png'), animations: 'disabled' });
    await page.addStyleTag({ content: '.backdrop{background:transparent!important;backdrop-filter:none!important}' });
    const results = await new AxeBuilder({ page }).include('.modal').withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze();
    expect(results.violations.map(({ id, nodes }) => ({ id, targets: nodes.map((n) => n.target) }))).toEqual([]);

    const next = modal.getByRole('button', { name: sample.next });
    await page.keyboard.press('Tab');
    await page.keyboard.press('Tab');
    await expect(next).toBeFocused();
    await page.keyboard.press('Enter');
    await expect(modal).toHaveCount(0);
    await expect(page.locator('.bank-info')).toContainText('۳ تراکنش');
    const report = page.locator('.bank-preview table.stmt');
    await expect(report.locator('tbody tr')).toHaveCount(3);
    await expect(report.locator('tbody .s-in')).toHaveText(['۲۴۰', '—', '-۱۵']);
    await expect(report.locator('tbody .s-out')).toHaveText(['—', '۳۵', '۲۰']);
    await expect(report.locator('tbody .s-bal')).toHaveText(['۱٬۲۴۰', '۱٬۲۰۵', '۱٬۱۷۰']);
    await expect(report.locator('tbody')).not.toContainText('۹٬۹۹۹');
    await report.screenshot({ path: info.outputPath('selected-sheet-preview.png'), animations: 'disabled' });
    await page.keyboard.press('Enter');
    await expect(doc.locator('table.stmt tbody tr')).toHaveCount(3);
    expect(errors).toEqual([]);
    expect(offTargetRequests(requests, baseURL)).toEqual([]);
  });
}

function ambiguousStatement({ date, description, balance }, heading, children) {
  const string = (ref, value) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
  const number = (ref, value) => `<c r="${ref}"><v>${value}</v></c>`;
  const columns = ['C', 'D', 'E'].slice(0, children.length);
  const balanceCol = children.length === 2 ? 'E' : 'F';
  const rows = [
    [string('A1', date), string('B1', description), string('C1', heading), string(balanceCol + '1', balance)],
    children.map((label, index) => string(columns[index] + '2', label)),
    [
      string('A3', '1405/05/11'), string('B3', 'Synthetic transfer'),
      ...columns.map((col, index) => number(col + '3', [25, 30, 10][index])), number(balanceCol + '3', 1020),
    ],
  ];
  const sheet = '<worksheet><sheetData>' +
    rows.map((cells, index) => `<row r="${index + 1}">${cells.join('')}</row>`).join('') +
    '</sheetData><mergeCells>' +
    ['A1:A2', 'B1:B2', 'C1:' + columns.at(-1) + '1', balanceCol + '1:' + balanceCol + '2']
      .map((ref) => `<mergeCell ref="${ref}"/>`).join('') +
    '</mergeCells></worksheet>';
  return Buffer.from(zipSync({ 'xl/worksheets/sheet1.xml': strToU8(sheet) }));
}

for (const options of [
  { lang: 'en', date: 'Date', description: 'Description', amount: 'Amount', balance: 'Balance',
    headers: ['Credit', 'Debit'], group: 'Amounts', unresolved: ['Code', 'Value'],
    warning: 'A grouped header does not uniquely identify its amount columns.' },
  { lang: 'fa', date: 'تاریخ', description: 'شرح', amount: 'مبلغ', balance: 'مانده',
    headers: ['واریز', 'برداشت'], group: 'مبالغ', unresolved: ['کد', 'ارزش'],
    warning: 'ستون‌های مبلغ در یک سرستون گروهی به‌روشنی مشخص نیستند.' },
]) {
  const [credit, debit] = options.headers;
  const scenarios = [
    ...options.headers.map((heading) => ({ title: heading, heading, children: [options.amount, options.amount] })),
    { title: 'group with unresolved children', heading: credit, children: options.unresolved },
    { title: 'group with duplicate named children', heading: options.group, children: [credit, credit, debit] },
  ];
  for (const { title, heading, children } of scenarios) {
    test(`ambiguous ${title} blocks import in ${options.lang}`, async ({ page, baseURL }, info) => {
      await page.route(/^https?:/, (route) => route.request().url().startsWith(baseURL + '/') ? route.continue() : route.abort());
      await openApp(page);
      if (await page.locator('html').getAttribute('lang') !== options.lang) await page.locator('#langToggle').click();
      const doc = page.locator('#preview');
      const original = await doc.innerHTML();
      await page.setInputFiles('#file', {
        name: 'fictional-ambiguous-statement.xlsx',
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer: ambiguousStatement(options, heading, children),
      });
      const status = page.locator('#status');
      await expect(status.locator('.status-text')).toContainText(options.warning);
      await status.screenshot({ path: info.outputPath('ambiguity-warning.png'), animations: 'disabled' });
      await expect(page.getByRole('dialog')).toHaveCount(0);
      expect(await doc.innerHTML()).toBe(original);
    });
  }
}
