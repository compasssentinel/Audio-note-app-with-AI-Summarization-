// Microphone recording with MediaRecorder, level metering and screen wake lock.
function pickMime() {
  const opts = ['audio/webm;codecs=opus', 'audio/webm', 'audio/mp4', 'audio/ogg;codecs=opus'];
  return opts.find((m) => window.MediaRecorder && MediaRecorder.isTypeSupported(m)) || '';
}

export class Recorder {
  constructor({ onLevel, onCheckpoint } = {}) {
    this.onLevel = onLevel;
    this.onCheckpoint = onCheckpoint; // called every ~15 s with the audio so far (crash safety)
    this.chunks = [];
    this.elapsed = 0;
    this.state = 'idle';
  }

  static supported() {
    return !!(navigator.mediaDevices?.getUserMedia && window.MediaRecorder);
  }

  async start() {
    this.stream = await navigator.mediaDevices.getUserMedia({
      audio: { echoCancellation: true, noiseSuppression: true, autoGainControl: true },
    });
    const mimeType = pickMime();
    this.rec = new MediaRecorder(this.stream, mimeType ? { mimeType, audioBitsPerSecond: 64000 } : undefined);
    this.mime = this.rec.mimeType || mimeType || 'audio/webm';
    this.rec.ondataavailable = (e) => {
      if (e.data?.size) this.chunks.push(e.data);
      if (this.chunks.length % 15 === 0) this.onCheckpoint?.(this.blob(), this.time());
    };
    this.rec.start(1000);
    this.state = 'recording';
    this.segStart = performance.now();
    this.meter();
    this.lock();
    this.onVis = () => document.visibilityState === 'visible' && this.state === 'recording' && this.lock();
    document.addEventListener('visibilitychange', this.onVis);
  }

  meter() {
    try {
      this.ctx = new (window.AudioContext || window.webkitAudioContext)();
      const src = this.ctx.createMediaStreamSource(this.stream);
      const an = this.ctx.createAnalyser();
      an.fftSize = 1024;
      src.connect(an);
      const buf = new Float32Array(an.fftSize);
      const tick = () => {
        if (this.state === 'idle') return;
        an.getFloatTimeDomainData(buf);
        let sum = 0;
        for (const v of buf) sum += v * v;
        this.onLevel?.(this.state === 'paused' ? 0 : Math.min(1, Math.sqrt(sum / buf.length) * 4));
        this.raf = requestAnimationFrame(tick);
      };
      tick();
    } catch {
      /* metering is optional */
    }
  }

  async lock() {
    try {
      this.wake = await navigator.wakeLock?.request('screen');
    } catch {
      /* not supported or denied */
    }
  }

  time() {
    return this.elapsed + (this.state === 'recording' ? (performance.now() - this.segStart) / 1000 : 0);
  }

  pause() {
    if (this.state !== 'recording') return;
    this.rec.pause();
    this.elapsed = this.time();
    this.state = 'paused';
  }

  resume() {
    if (this.state !== 'paused') return;
    this.rec.resume();
    this.segStart = performance.now();
    this.state = 'recording';
  }

  blob() {
    return new Blob(this.chunks, { type: this.mime });
  }

  stop() {
    return new Promise((resolve) => {
      const duration = this.time();
      this.rec.onstop = () => {
        this.cleanup();
        resolve({ blob: this.blob(), mime: this.mime, duration });
      };
      this.state = 'stopping';
      this.rec.stop();
    });
  }

  cleanup() {
    this.state = 'idle';
    cancelAnimationFrame(this.raf);
    this.stream?.getTracks().forEach((t) => t.stop());
    this.ctx?.close().catch(() => {});
    this.wake?.release?.().catch(() => {});
    document.removeEventListener('visibilitychange', this.onVis);
  }
}
