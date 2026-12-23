import { expect, test } from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('file URLs and composition confirmation in a scaled tab strip', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ime-'))
  const path = join(dir, '文档 #1.md')
  await writeFile(path, '# Test')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'wayland-input',
    openFile: pathToFileURL(path).href,
    settings: { uiScale: 1.5 },
  })
  try {
    const page = await waitForPageWithUrl(launched.app, 'shell/out')
    const tab = page.locator('.tab-bar .tab-item:not(.tab-home)')
    await expect(tab).toContainText('文档 #1.md')
    await expect.poll(() => tab.evaluate((el) => el.currentCSSZoom)).toBeCloseTo(1.5)
    await tab.dblclick()
    const field = page.locator('.tab-rename-input')
    await expect(field).toBeFocused()
    await field.evaluate((el) => {
      const init = { bubbles: true }
      el.dispatchEvent(new CompositionEvent('compositionstart', init))
      el.dispatchEvent(new KeyboardEvent('keydown', { ...init, key: 'Enter', isComposing: true }))
      el.dispatchEvent(new CompositionEvent('compositionend', init))
      el.dispatchEvent(new KeyboardEvent('keydown', { ...init, key: 'Enter' }))
    })
    await expect(field).toBeFocused()
    await field.press('Escape')
    await expect(field).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'wayland-input')
    await rm(dir, { recursive: true, force: true })
  }
})
