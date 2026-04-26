(() => {
  const THEME_KEY = 'hermes-theme'

  const FORCE_THEME = 'hermes-official-light'

  localStorage.setItem(THEME_KEY, FORCE_THEME)

  const root = document.documentElement

  root.classList.remove('light', 'dark', 'system')
  root.classList.add('light')

  root.setAttribute('data-theme', FORCE_THEME)
  root.style.setProperty('color-scheme', 'light')
})()
