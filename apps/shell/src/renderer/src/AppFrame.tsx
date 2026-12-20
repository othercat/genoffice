import { Studio } from './Studio'
import { STUDIO_WIDTH } from '../../shared/studio-api'
import { useEffect, useState } from 'react'
import { Home } from './Home'
import { TabBar } from './TabBar'

export function AppFrame() {
  // Older builds wrote 'open' on first launch, even if nobody used the panel.
  const [studioOpen, setStudioOpen] = useState(
    () => localStorage.getItem('studio.panel.choice') === 'open',
  )
  const [activePath, setActivePath] = useState<string>()
  useEffect(() => {
    window.officeStudio.panel(studioOpen)
  }, [studioOpen])
  const [homeActive, setHomeActive] = useState(true)
  useEffect(() => {
    const applyTabs = (tabs: Awaited<ReturnType<typeof window.aiOfficeTabs.list>>) => {
      const active = tabs.find((tab) => tab.active)
      setActivePath(active?.filePath)
      setHomeActive(!active || active.kind === 'home')
    }
    void window.aiOfficeTabs.list().then(applyTabs)
    return window.aiOfficeTabs.onChanged(applyTabs)
  }, [])

  return (
    <div className="app-frame">
      <TabBar
        studioOpen={studioOpen}
        toggleStudio={() => {
          localStorage.setItem('studio.panel.choice', studioOpen ? 'closed' : 'open')
          setStudioOpen(!studioOpen)
        }}
      />
      {studioOpen && <Studio activePath={activePath} />}
      {/* docs/sheets tabs render as WebContentsView children of this window, positioned
       * by the main process to cover this area — only Home paints its own content here. */}
      <div
        className="app-frame-content"
        style={{
          marginLeft: studioOpen ? STUDIO_WIDTH : 0,
          visibility: homeActive ? 'visible' : 'hidden',
        }}
      >
        <Home />
      </div>
    </div>
  )
}
