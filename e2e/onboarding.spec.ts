import { test, expect, type Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

async function expectDirectHome(page: Page): Promise<void> {
  await expect(page.locator('.quick-card').first()).toContainText('AI Docs')
  await expect(page.locator('.onb-overlay, .home-hero')).toHaveCount(0)
  await expect(page.getByRole('button', { name: /Sign in|Rate GenOffice/i })).toHaveCount(0)
  await expect(page.getByRole('dialog')).toHaveCount(0)
}

test.describe('direct startup', () => {
  test('a fresh profile can create a document immediately and restart without prompts', async () => {
    const first = await launchShell({ videoDir: 'direct-start' })
    try {
      await expectDirectHome(first.page)
      await first.page.locator('.quick-card').first().click()
      const editor = await waitForPageWithUrl(first.app, '://docs/')
      await expect(editor.locator('.ProseMirror').first()).toBeVisible()
      await expect(editor.locator('.ai-dock.collapsed .ai-rail')).toBeVisible()
      await expect(editor.locator('.ai-composer textarea')).toBeHidden()
    } finally {
      await closeAndSaveVideo(first)
    }

    const restarted = await launchShell({
      userDataDir: first.userDataDir,
      videoDir: 'direct-restart',
    })
    try {
      await expectDirectHome(restarted.page)
      await restarted.page.getByRole('button', { name: 'Settings', exact: true }).click()
      await expect(
        restarted.page.locator('.set-nav-item').filter({ hasText: 'General' }),
      ).toBeVisible()
    } finally {
      await closeAndSaveVideo(restarted)
    }
  })

  test('a legacy unseen flag does not block startup or override the saved panel choice', async () => {
    const launched = await launchShell({
      settings: { onboardingSeen: false, aiPanelOpenInNewDocs: true },
      videoDir: 'legacy-start',
    })
    try {
      await expectDirectHome(launched.page)
      await launched.page.locator('.quick-card').first().click()
      const editor = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(editor.locator('.ai-composer textarea')).toBeVisible()
    } finally {
      await closeAndSaveVideo(launched)
    }
  })
})
