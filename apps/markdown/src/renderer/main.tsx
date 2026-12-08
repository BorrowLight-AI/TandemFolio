// Modified by TandemFolio contributors: initialize the shared UI-language preference.
import { createRoot } from 'react-dom/client'
import { getUiLanguageSnapshot, htmlLang } from '@genoffice/i18n'
import { readSafeStorageItem } from '@tandemfolio/host-bridge'
import { installScreenTips } from '@genoffice/ui'
import App from './App'
import { LocaleProvider } from './i18n/locale'
import '@genoffice/ui/tokens.css'
import '@genoffice/ui/screentip.css'
import '@genoffice/ui/dropdown.css'
import '@genoffice/ui/language-menu.css'
import 'katex/dist/katex.min.css'
import katexLayout from 'katex/dist/katex.min.css?raw'
import './styles.css'
import './markdown-themes.css'
import { loadPaperTheme } from './paper-theme'

loadPaperTheme()

const mathStyles = document.createElement('style')
mathStyles.textContent = katexLayout
document.head.prepend(mathStyles)

installScreenTips()

const lang = getUiLanguageSnapshot().lang
document.documentElement.lang = htmlLang(lang)

const preferredTheme = readSafeStorageItem('tandemfolio.theme')
if (preferredTheme === 'light' || preferredTheme === 'dark') {
  document.documentElement.dataset.theme = preferredTheme
}

createRoot(document.getElementById('root')!).render(
  <LocaleProvider initial={lang}>
    <App />
  </LocaleProvider>,
)
