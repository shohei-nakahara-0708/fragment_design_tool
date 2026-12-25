import { useCallback, useEffect, useRef, useState } from "react";
import { editable, EDITABLE_FIELDS, jsonOptions, request, same } from "./regeneronApi";

export default function useFragmentDraft(card, onSaved) {
  const [draft, setDraft] = useState(() => editable(card));
  const [status, setStatus] = useState("saved");
  const [error, setError] = useState("");
  const current = useRef(editable(card));
  const baseline = useRef(editable(card));
  const version = useRef(card.updated_at || "");
  const queue = useRef(Promise.resolve());
  const timer = useRef(null);
  const savedCallback = useRef(onSaved);
  useEffect(() => { savedCallback.current = onSaved; }, [onSaved]);

  const flush = useCallback(() => {
    clearTimeout(timer.current);
    const task = queue.current.then(async () => {
      while (true) {
        const snapshot = { ...current.current };
        const changes = Object.fromEntries(EDITABLE_FIELDS.filter((key) => !same(snapshot[key], baseline.current[key])).map((key) => [key, snapshot[key]]));
        if (!Object.keys(changes).length) { setStatus("saved"); return; }
        setStatus("saving"); setError("");
        try {
          const saved = await (await request(`/cards/${card.id}`, jsonOptions("PATCH", changes, { keepalive: true }))).json();
          const nextBase = editable(saved);
          const next = { ...current.current };
          for (const key of EDITABLE_FIELDS) {
            if (same(next[key], snapshot[key])) next[key] = nextBase[key];
          }
          baseline.current = nextBase; current.current = next; version.current = saved.updated_at || "";
          setDraft(next); savedCallback.current?.(saved);
        } catch (err) {
          setError(err.message); setStatus("error"); throw err;
        }
      }
    });
    queue.current = task.catch(() => {});
    return task;
  }, [card.id]);

  const change = useCallback((changes) => {
    current.current = { ...current.current, ...changes };
    setDraft(current.current); setStatus("waiting"); setError("");
    clearTimeout(timer.current);
    timer.current = setTimeout(() => { void flush().catch(() => {}); }, 650);
  }, [flush]);

  useEffect(() => {
    // Synchronize new server mail without replacing unsaved input or older acknowledgements.
    const task = setTimeout(() => {
      if ((card.updated_at || "") <= version.current) return;
      const nextBase = editable(card), next = { ...current.current };
      for (const key of EDITABLE_FIELDS) if (same(next[key], baseline.current[key])) next[key] = nextBase[key];
      baseline.current = nextBase; current.current = next; version.current = card.updated_at || "";
      setDraft(next);
    }, 0);
    return () => clearTimeout(task);
  }, [card]);

  useEffect(() => {
    const beforeUnload = (event) => {
      if (EDITABLE_FIELDS.some((key) => !same(current.current[key], baseline.current[key]))) { event.preventDefault(); event.returnValue = ""; }
    };
    window.addEventListener("beforeunload", beforeUnload);
    return () => { window.removeEventListener("beforeunload", beforeUnload); clearTimeout(timer.current); void flush().catch(() => {}); };
  }, [flush]);
  return { draft, change, flush, status, error };
}
