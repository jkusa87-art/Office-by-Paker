/** Only the current request may update the wizard or finish the document. */
export function wizardRequest(bg: HTMLElement, button: HTMLButtonElement, busy: string) {
  const label = button.textContent;
  let current: { controller?: AbortController } | undefined;
  function cancel() {
    const previous = current;
    if (!previous) return;
    current = undefined;
    button.disabled = false;
    button.textContent = label;
    previous.controller?.abort();
  }
  bg.addEventListener('input',cancel);
  bg.addEventListener('click', e => {
    if ((e.target as Element).closest('.wiz-mic,[data-x=voice]')) cancel();
  }, true);
  async function run<T>(build: (signal?: AbortSignal) => Promise<T | null>,
    apply: (result:T) => void, report: (message:string) => void) {
    if (current || !bg.isConnected) return;
    const request = { controller: typeof AbortController === 'function' ? new AbortController() : undefined };
    current = request;
    button.disabled = true;
    button.textContent = busy;
    try {
      const result = await build(request.controller?.signal);
      if (current === request && bg.isConnected && result !== null) apply(result);
    } catch (e) {
      if (current === request && bg.isConnected) report(e instanceof Error ? e.message : String(e));
    } finally {
      if (current === request) {
        current = undefined;
        button.disabled = false;
        button.textContent = label;
      }
    }
  }
  return {run,cancel};
}

export function wizardJson(text: string): unknown {
  const fenced = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(text.trim());
  try { return JSON.parse(fenced?.[1] ?? text.trim()); }
  catch { throw new Error('Nie udało się odczytać odpowiedzi asystenta. Spróbuj ponownie.'); }
}
