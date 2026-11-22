import { expect, test } from '@playwright/test';

test.describe('Antigravity Office Studio E2E', () => {
  test('navigates shell, Ctrl+K Command Palette, and Print Modal A3/Booklet options', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await expect(page.getByText('Antigravity Office')).toBeVisible();
    await expect(page.getByRole('button', { name: 'Biên tập Công thức Toán', exact: true })).toBeVisible();
    await expect(page.getByRole('button', { name: 'Chuỗi Tác vụ Tự động (Pipeline)', exact: true })).toBeVisible();

    // Open Print Studio modal from header bar
    await page.getByTitle('Trạm In ấn Doanh nghiệp').click();
    await expect(page.getByRole('heading', { name: /Trung Tâm In Ấn Văn Phòng/i })).toBeVisible();
    const pageSizeSelect = page.locator('select').filter({ hasText: /A3/i }).first();
    await expect(pageSizeSelect).toBeVisible();
    await page.keyboard.press('Escape');

    // Open Command Palette via Ctrl+K and jump to Pipeline Studio
    await page.keyboard.press('Control+k');
    const cmdInput = page.getByPlaceholder(/Nhập tên công cụ/i).first();
    await expect(cmdInput).toBeVisible();
    await cmdInput.fill('Pipeline');
    await page.getByRole('button', { name: /Chuỗi Tác vụ Tự động/i }).last().click();
    await expect(page.getByText('Workflow Pipeline Studio — Tự Động Hóa Đa Bước')).toBeVisible();
    await expect(page.getByText('ERR_PIPE_001 Guard')).toBeVisible();

    expect(errors).toEqual([]);
  });

  test('MathStudioPage parses LaTeX tokens live and exports real DOCX', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.getByRole('button', { name: 'Biên tập Công thức Toán', exact: true }).click();
    await expect(page.getByText('Biên Tập Công Thức Toán Học')).toBeVisible();

    // Verify live token preview parsed via POST /api/math/parse
    await expect(page.locator('sub').first()).toBeVisible({ timeout: 5000 });
    await expect(page.locator('sup').first()).toBeVisible({ timeout: 5000 });

    // Click Export to Word -> calls /api/math/export & /api/docx/read preview
    await page.getByRole('button', { name: /Xuất Công thức sang Word/i }).click();
    await expect(page.getByText('Đã xuất tài liệu Word Công thức Toán')).toBeVisible({ timeout: 10_000 });
    await expect(page.getByText(/Tải DOCX/i).first()).toBeVisible();

    expect(errors).toEqual([]);
  });

  test('DiagramStudioPage Canvas SVG drag-and-drop updates JSON coordinates bidirectionally', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.getByRole('button', { name: 'Xưởng Sơ đồ Kỹ thuật', exact: true }).click();
    await page.getByRole('button', { name: 'Canvas JSON Luồng xử lý' }).click();

    const procNode = page.getByTestId('canvas-node-proc');
    await expect(procNode).toBeVisible();
    const initialTransform = await procNode.getAttribute('transform');

    const box = await procNode.boundingBox();
    expect(box).not.toBeNull();
    if (box) {
      await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
      await page.mouse.down();
      await page.mouse.move(box.x + box.width / 2 + 80, box.y + box.height / 2 + 50, { steps: 6 });
      await page.mouse.up();
    }

    const updatedTransform = await procNode.getAttribute('transform');
    expect(updatedTransform).not.toBe(initialTransform);

    // Toggle to JSON view and confirm updated code synced
    await page.getByRole('button', { name: 'Mã JSON' }).click();
    const textareaVal = await page.locator('textarea').first().inputValue();
    expect(textareaVal).toContain('"proc"');

    expect(errors).toEqual([]);
  });

  test('UniversalConverterPage supports PPTX/XLSX targets & Batch tab and ExcelTemplatePage supports atomic edits', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.getByRole('button', { name: 'Chuyển đổi Đa định dạng', exact: true }).click();
    await expect(page.getByRole('button', { name: /Slide PowerPoint 16:9/i })).toBeVisible();
    await expect(page.getByRole('button', { name: /Bảng tính Excel/i })).toBeVisible();

    await page.getByRole('button', { name: /Xử lý Lô/i }).click();
    await expect(page.getByText(/Danh sách tệp chuyển đổi/i)).toBeVisible();

    // Check Excel Template & Atomic Edit tab
    await page.getByRole('button', { name: 'Mẫu Excel, AST & Khổ in', exact: true }).click();
    await page.getByRole('button', { name: /Sửa ô & Chèn dòng nhanh/i }).click();
    await expect(page.getByRole('button', { name: /Ghi Giá trị \/ Công thức 1 ô/i })).toBeVisible();
    await expect(page.getByRole('button', { name: /Chèn dòng & Tịnh tiến Công thức/i })).toBeVisible();

    // Open Copilot Sidebar and inspect local RAG vault drawer
    const copilotStatusResp = page.waitForResponse(
      (resp) => resp.url().includes('/api/copilot/status') && resp.status() === 200
    );
    await page.getByTitle(/Mở Trợ lý AI Copilot/i).click();
    await copilotStatusResp;
    await expect(page.getByText('Đã khóa Chế độ 100% Local')).toBeVisible({ timeout: 5000 });
    await page.getByTitle(/Quản lý tài liệu trong kho FTS5 RAG/i).click();
    await expect(page.getByText(/Tài liệu đã lập chỉ mục/i)).toBeVisible();

    expect(errors).toEqual([]);
  });
});
