/**
 * Offscreen document used for one thing: sound. An MV3 service worker cannot play audio, so the worker
 * creates this page and messages it when a new message arrives.
 */
function chime(): void {
  const context = new AudioContext()
  void context.resume()
  const master = context.createGain()
  master.gain.value = 0.12
  master.connect(context.destination)
  const now = context.currentTime
  for (const [index, frequency] of [880, 1174.66].entries()) {
    const start = now + index * 0.15
    const oscillator = context.createOscillator()
    const envelope = context.createGain()
    oscillator.type = 'sine'
    oscillator.frequency.value = frequency
    envelope.gain.setValueAtTime(0.0001, start)
    envelope.gain.exponentialRampToValueAtTime(0.6, start + 0.02)
    envelope.gain.exponentialRampToValueAtTime(0.0001, start + 0.4)
    oscillator.connect(envelope)
    envelope.connect(master)
    oscillator.start(start)
    oscillator.stop(start + 0.45)
  }
  window.setTimeout(() => void context.close(), 1200)
}

chrome.runtime.onMessage.addListener((message: { type?: string } | undefined) => {
  if (message?.type === 'courier:chime') chime()
})
