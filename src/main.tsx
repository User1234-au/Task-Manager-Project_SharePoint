import React from 'react'
import ReactDOM from 'react-dom/client'
import PowerProvider from './PowerProvider'
import App from './App'
import './index.css'

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <PowerProvider>
      <App />
    </PowerProvider>
  </React.StrictMode>,
)