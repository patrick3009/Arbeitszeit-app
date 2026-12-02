import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.tsx'

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
)

if ('serviceWorker' in navigator && import.meta.env.PROD) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js')
    // Excel-Bibliothek vorladen, damit der Export auch offline klappt
    setTimeout(() => { import('exceljs'); import('jspdf') }, 3000)
  })
}

// Daten im Browser dauerhaft speichern lassen (Schutz vor automatischem Löschen)
navigator.storage?.persist?.()
