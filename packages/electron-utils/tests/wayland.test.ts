import { describe, expect, it } from 'vitest'
import { isNativeWayland } from '../src/wayland'

describe('Electron display backend', () => {
  const hybrid = { XDG_SESSION_TYPE: 'wayland', DISPLAY: ':0', WAYLAND_DISPLAY: 'wayland-1' }
  it('keeps explicit overrides ahead of auto detection', () => {
    expect(isNativeWayland('linux', ['--ozone-platform=x11'], hybrid)).toBe(false)
    expect(isNativeWayland('linux', ['--ozone-platform=auto'], hybrid)).toBe(true)
    expect(isNativeWayland('linux', ['--ozone-platform=wayland'], { DISPLAY: ':0' })).toBe(true)
    expect(isNativeWayland('linux', ['--', '--ozone-platform=x11'], hybrid)).toBe(true)
  })
  it('only applies compositor placement to native Linux sessions', () => {
    expect(isNativeWayland('darwin', [], hybrid)).toBe(false)
    expect(isNativeWayland('win32', [], hybrid)).toBe(false)
    expect(isNativeWayland('linux', [], { WAYLAND_DISPLAY: 'wayland-0' })).toBe(true)
    expect(isNativeWayland('linux', [], { ...hybrid, XDG_SESSION_TYPE: 'x11' })).toBe(false)
    expect(isNativeWayland('linux', [], {})).toBe(false)
  })
})
