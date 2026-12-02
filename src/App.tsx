import { useState } from 'react';
import { ExportTab } from './components/ExportTab';
import { SettingsTab } from './components/SettingsTab';
import { WorkTab } from './components/WorkTab';

const TABS = [
  { id: 'work', label: 'Zeit', title: 'Arbeitszeit', icon: '⏱' },
  { id: 'export', label: 'Spesen & Export', title: 'Spesen & Export', icon: '📊' },
  { id: 'settings', label: 'Mehr', title: 'Einstellungen', icon: '⚙' },
] as const;
type TabId = (typeof TABS)[number]['id'];

export default function App() {
  const [tab, setTab] = useState<TabId>('work');
  return (
    <div className="app">
      <header className="topbar">
        <h1>{TABS.find((t) => t.id === tab)!.title}</h1>
      </header>
      <main className="content">
        {tab === 'work' && <WorkTab />}
        {tab === 'export' && <ExportTab />}
        {tab === 'settings' && <SettingsTab />}
      </main>
      <nav className="tabbar">
        {TABS.map((t) => (
          <button key={t.id} className={tab === t.id ? 'active' : ''} onClick={() => setTab(t.id)}>
            <span className="tab-icon" aria-hidden>{t.icon}</span>
            <span>{t.label}</span>
          </button>
        ))}
      </nav>
    </div>
  );
}
