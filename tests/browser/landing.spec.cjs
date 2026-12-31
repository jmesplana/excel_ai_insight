const { test, expect } = require('@playwright/test');
const fs = require('fs');

test('landing stays readable across screen sizes and both entry points open the workflow', async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#landing-page h1')).toHaveText('Turn thousands of community comments into coded, reviewable data.');
    await expect(page.locator('#step-1')).toBeHidden();
    for (const width of [1440, 768, 390, 320]) {
        await page.setViewportSize({ width, height: 1000 });
        await expect(page.locator('#get-started-btn')).toBeVisible();
        expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
        await page.screenshot({ path: `/tmp/aidstack-landing-${width}.png`, fullPage: true, animations: 'disabled' });
    }
    await page.locator('#get-started-btn').click();
    await expect(page.locator('#landing-page')).toBeHidden();
    await expect(page.locator('#step-1')).toBeVisible();
    await page.setViewportSize({ width: 1440, height: 1000 });
    await page.locator('#home-link').click();
    await expect(page.locator('#landing-page')).toBeVisible();
    await page.locator('#theme-toggle').click();
    await expect(page.locator('body')).toHaveClass(/dark-mode/);
    await expect(page.locator('body')).toHaveCSS('background-color', 'rgb(15, 23, 42)');
    await page.screenshot({ path: '/tmp/aidstack-landing-dark.png', fullPage: true, animations: 'disabled' });
    await page.locator('#start-analyzing-btn').click();
    await expect(page.locator('#step-1')).toBeVisible();
    await expect(page.locator('#landing-page')).toBeHidden();
});

test('the page offers both products, and the workspace opens without signing in', async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#products h3')).toHaveText(['Workspace', 'Pipeline Studio']);
    await expect(page.locator('#pipeline-intro a[href="/pipeline"]')).toBeVisible();
    await page.locator('[data-open-workspace]').click();
    await expect(page.locator('#step-1')).toBeVisible();
    await expect(page).toHaveURL(/\/$/);
});

test('the sample replays and downloads without contacting a server', async ({ page }) => {
    await page.goto('/', { waitUntil: 'networkidle' });
    const requests = [];
    page.on('request', request => { if (/^http/.test(request.url())) requests.push(request.url()); });
    await page.locator('#try-sample-btn').click();
    await expect(page.locator('#sample .is-pending').first()).toBeAttached();
    await expect(page.locator('#sample-status')).toHaveText('4 coded, 1 to check');
    await expect(page.locator('#sample .is-pending')).toHaveCount(0);
    const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#download-sample-btn').click()]);
    const lines = fs.readFileSync(await download.path(), 'utf8').trim().split('\r\n');
    expect(lines).toHaveLength(6);
    expect(lines[3]).toBe('Quand aura lieu la prochaine distribution ?,When is the next distribution?,Food assistance,0.48,Yes');
    expect(requests).toEqual([]);
});

test('logo and favicon files load on public pages', async ({ page }) => {
    for (const path of ['/', '/about', '/how-it-works', '/pipeline']) {
        await page.goto(path);
        expect(await page.locator('.navbar-brand img').evaluate(img => img.naturalWidth)).toBeGreaterThan(0);
        expect((await page.request.get(await page.locator('link[rel=icon]').getAttribute('href'))).ok()).toBe(true);
    }
});
