import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App'
import './index.css'
import { installNetworkInterceptor } from './utils/privacyAudit'
import { PrivacyAuditBadge } from './components/PrivacyAuditBadge'

if (import.meta.env.DEV) {
  installNetworkInterceptor({ strict: true })
}

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
    {import.meta.env.DEV && <PrivacyAuditBadge />}
  </React.StrictMode>,
)
