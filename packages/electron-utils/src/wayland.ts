/**
 * Electron 38+ defaults to auto. Respect an explicit XWayland override even
 * inside a Wayland session. DISPLAY often coexists with WAYLAND_DISPLAY.
 * Keep this decision in the main process (sandboxed preloads lack the env).
 */
export function isNativeWayland(
  platform: string = process.platform,
  argv: readonly string[] = process.argv,
  env: NodeJS.ProcessEnv = process.env,
): boolean {
  if (platform !== 'linux') return false
  let ozone = 'auto'
  for (const arg of argv) {
    if (arg === '--') break
    if (arg.startsWith('--ozone-platform=')) ozone = arg.slice('--ozone-platform='.length)
  }
  if (ozone !== 'auto') return ozone === 'wayland'
  if (env.XDG_SESSION_TYPE) return env.XDG_SESSION_TYPE === 'wayland'
  return Boolean(env.WAYLAND_DISPLAY && !env.DISPLAY)
}
