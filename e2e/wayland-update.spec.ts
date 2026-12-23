import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('Wayland update card fits the localized content at output scale', async () => {
  test.skip(process.platform !== 'linux' || process.env.XDG_SESSION_TYPE !== 'wayland')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'wayland-update',
    lang: 'zh',
    env: { GENOFFICE_FAKE_UPDATE: '0.99.1' },
  })
  try {
    const page = await waitForPageWithUrl(launched.app, 'update.html')
    await expect(page.locator('body')).toHaveClass(/fit-card/)
    await expect(page.locator('#headline')).not.toBeEmpty()
    const gap = () =>
      page.evaluate(() =>
        Math.abs(
          window.innerHeight - document.querySelector('#card')!.getBoundingClientRect().height,
        ),
      )
    await expect.poll(gap).toBeLessThanOrEqual(1)
    const before = await page.evaluate(() => window.innerHeight)
    await page.evaluate(() => {
      document.querySelector('#desc')!.textContent = 'Longer localized message. '.repeat(10)
    })
    await expect.poll(gap).toBeLessThanOrEqual(1)
    await expect.poll(() => page.evaluate(() => window.innerHeight)).toBeGreaterThan(before)
    await expect(page.locator('#later')).toBeInViewport()
  } finally {
    await closeAndSaveVideo(launched, 'wayland-update')
  }
})
