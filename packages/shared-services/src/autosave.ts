export interface Autosave {
  /** Changes how often the save runs. Takes effect from the next tick. */
  setInterval(seconds: number): void;
  /** Runs the save now, outside the schedule. */
  flush(): Promise<void>;
  stop(): void;
}

/**
 * Runs `save` on a timer. A save that is still running is never started twice,
 * and a failing save is reported but does not stop the timer.
 */
export function startAutosave(
  seconds: number,
  save: () => Promise<void>,
  onError: (error: unknown) => void = () => {},
): Autosave {
  let running: Promise<void> | null = null;
  let timer: ReturnType<typeof setInterval> | null = null;

  const run = (): Promise<void> => {
    if (running) return running;
    running = save()
      .catch(onError)
      .finally(() => {
        running = null;
      });
    return running;
  };

  const schedule = (everySeconds: number) => {
    if (timer !== null) clearInterval(timer);
    timer = setInterval(() => void run(), Math.max(1, everySeconds) * 1000);
  };

  schedule(seconds);

  return {
    setInterval: schedule,
    flush: run,
    stop() {
      if (timer !== null) clearInterval(timer);
      timer = null;
    },
  };
}
