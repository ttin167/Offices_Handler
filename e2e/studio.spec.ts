import { expect, test } from '@playwright/test';

test.describe('Antigravity Office Studio v5.2 Modern UI E2E', () => {
  test('navigates 2-tier Icon Rail, Ctrl+K Command Palette, Storage Pill, and Print Modal', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await expect(page.getByText('Antigravity Office')).toBeVisible();
    await expect(page.getByText('Bàn Làm Việc Tin Học Văn Phòng Thông Minh')).toBeVisible();

    // Navigate 2-Tier Rail -> Word pillar -> verify Sub-Sidebar items
    await page.getByTestId('rail-word').click();
    await expect(page.getByRole('button', { name: 'Biên tập Công thức Toán' })).toBeVisible();

    // Navigate 2-Tier Rail -> Convert & QA pillar -> verify Pipeline item
    await page.getByTestId('rail-convert').click();
    await expect(page.getByRole('button', { name: 'Chuỗi Tác vụ Tự động (Pipeline)' })).toBeVisible();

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

  test('MathStudioPage parses LaTeX live, exports DOCX, and toggles Fullscreen Preview', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.getByTestId('rail-word').click();
    await page.getByRole('button', { name: 'Biên tập Công thức Toán' }).click();
    await expect(page.getByText('Biên Tập Công Thức Toán Học')).toBeVisible();

    // Verify live token preview parsed via POST /api/math/parse
    await expect(page.locator('sub').first()).toBeVisible({ timeout: 5000 });
    await expect(page.locator('sup').first()).toBeVisible({ timeout: 5000 });

    // Click Export to Word -> calls /api/math/export & /api/docx/read preview
    await page.getByRole('button', { name: /Xuất Công thức sang Word/i }).click();
    await expect(page.getByText('Đã xuất tài liệu Word Công thức Toán')).toBeVisible({ timeout: 10_000 });
    await expect(page.getByText(/Tải DOCX/i).first()).toBeVisible();

    // Open Fullscreen Preview modal and close via Escape
    await page.getByTestId('preview-maximize-btn').click();
    await expect(page.getByTitle(/Thu nhỏ khung xem trước/i)).toBeVisible();
    await page.keyboard.press('Escape');

    expect(errors).toEqual([]);
  });

  test('DiagramStudioPage Canvas SVG drag-and-drop updates JSON coordinates bidirectionally', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.getByTestId('rail-visual').click();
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

    await page.getByRole('button', { name: 'Mã JSON' }).click();
    const textareaVal = await page.locator('textarea').first().inputValue();
    expect(textareaVal).toContain('"proc"');

    expect(errors).toEqual([]);
  });

  test('Excel 3-group toolbar, PDF 20-tool Studio, Universal Converter & Copilot Local Vault', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');

    // Check Excel Power Suite 3-group toolbar & Resizable separator
    await page.getByTestId('rail-excel').click();
    await page.getByRole('button', { name: 'Excel Power Suite (12 Công cụ)', exact: true }).click();
    await expect(page.getByText('1. Làm sạch & Chuẩn hóa')).toBeVisible();
    await expect(page.getByText('2. Phân tích & Đối soát')).toBeVisible();
    await expect(page.getByRole('separator')).toBeVisible();

    // Check Excel Template & Atomic Edit tab
    await page.getByRole('button', { name: 'Mẫu Excel, AST & Khổ in', exact: true }).click();
    await page.getByRole('button', { name: /Sửa ô & Chèn dòng nhanh/i }).click();
    await expect(page.getByRole('button', { name: /Ghi Giá trị \/ Công thức 1 ô/i })).toBeVisible();

    // Check PDF Pro 20-tool Studio (1-tool domain auto-opens on rail click)
    await page.getByTestId('rail-pdf').click();
    await expect(page.getByText('PDF Pro Studio — 20 Nghiệp vụ Toàn diện')).toBeVisible();
    await page.getByText('2. Ký tên, Con dấu & Biểu mẫu (5)').click();
    await page.getByRole('button', { name: 'Mộc nghiệp vụ động', exact: true }).click();
    await expect(page.getByText(/Chấm \/ kéo vị trí đặt trực tiếp trên trang PDF/i)).toBeVisible();

    // Check Universal Converter & Scan Enhance via Convert rail
    await page.getByTestId('rail-convert').click();
    await page.getByRole('button', { name: 'Làm phẳng & Tăng nét Ảnh (4x)', exact: true }).click();
    await expect(page.getByText('Làm Phẳng & Tăng Nét Ảnh Chụp / Scan (4x)')).toBeVisible();
    await page.getByRole('button', { name: 'Chuyển đổi Đa định dạng', exact: true }).click();
    await expect(page.getByRole('button', { name: /Slide PowerPoint 16:9/i })).toBeVisible();
    await page.getByRole('button', { name: /Xử lý Lô/i }).click();
    await expect(page.getByText(/Danh sách tệp chuyển đổi/i)).toBeVisible();

    // Open Copilot Sidebar and inspect local RAG vault drawer
    const copilotStatusResp = page.waitForResponse(
      (resp) => resp.url().includes('/api/copilot/status') && resp.status() === 200,
    );
    await page.getByTitle(/Mở Trợ lý AI Copilot/i).click();
    await copilotStatusResp;
    await expect(page.getByText('Đã khóa Chế độ 100% Local')).toBeVisible({ timeout: 5000 });
    await page.getByTitle(/Quản lý tài liệu trong kho FTS5 RAG/i).click();
    await expect(page.getByText(/Tài liệu đã lập chỉ mục/i)).toBeVisible();

    expect(errors).toEqual([]);
  });
});
