import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';

interface TooltipState {
  text: string;
  rect: { left: number; right: number; top: number; bottom: number; width: number };
}

export const GlobalTooltipLayer: React.FC = () => {
  const [tip, setTip] = useState<TooltipState | null>(null);
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null);
  const tipElRef = useRef<HTMLDivElement>(null);
  const timerRef = useRef<number | null>(null);
  const lastHiddenAtRef = useRef<number>(0);
  const activeTargetRef = useRef<HTMLElement | null>(null);
  const visibleRef = useRef<boolean>(false);

  useEffect(() => {
    const clearTimer = () => {
      if (timerRef.current !== null) {
        window.clearTimeout(timerRef.current);
        timerRef.current = null;
      }
    };

    const hideTip = () => {
      clearTimer();
      if (visibleRef.current) {
        lastHiddenAtRef.current = Date.now();
      }
      visibleRef.current = false;
      activeTargetRef.current = null;
      setTip(null);
      setPos(null);
    };

    const showForTarget = (el: HTMLElement) => {
      const text = el.getAttribute('data-tip')?.trim();
      if (!text) return;
      const r = el.getBoundingClientRect();
      if (r.width === 0 && r.height === 0) return;
      visibleRef.current = true;
      setTip({
        text,
        rect: {
          left: r.left,
          right: r.right,
          top: r.top,
          bottom: r.bottom,
          width: r.width,
        },
      });
    };

    const handlePointerOver = (e: PointerEvent) => {
      const target = (e.target as HTMLElement | null)?.closest?.('[data-tip]') as HTMLElement | null;
      if (!target) {
        hideTip();
        return;
      }
      if (activeTargetRef.current === target) return;

      clearTimer();
      activeTargetRef.current = target;

      const recentlyVisible = visibleRef.current || Date.now() - lastHiddenAtRef.current < 180;
      const delay = recentlyVisible ? 15 : 100;
      timerRef.current = window.setTimeout(() => {
        if (activeTargetRef.current === target && document.contains(target)) {
          showForTarget(target);
        }
      }, delay);
    };

    const handlePointerOut = (e: PointerEvent) => {
      const current = activeTargetRef.current;
      if (!current) return;
      const related = e.relatedTarget as HTMLElement | null;
      if (related && current.contains(related)) return;
      const nextTarget = related?.closest?.('[data-tip]') as HTMLElement | null;
      if (nextTarget === current) return;
      hideTip();
    };

    document.addEventListener('pointerover', handlePointerOver, true);
    document.addEventListener('pointerout', handlePointerOut, true);
    document.addEventListener('pointerdown', hideTip, true);
    window.addEventListener('scroll', hideTip, true);
    window.addEventListener('blur', hideTip);
    window.addEventListener('keydown', hideTip);

    return () => {
      clearTimer();
      document.removeEventListener('pointerover', handlePointerOver, true);
      document.removeEventListener('pointerout', handlePointerOut, true);
      document.removeEventListener('pointerdown', hideTip, true);
      window.removeEventListener('scroll', hideTip, true);
      window.removeEventListener('blur', hideTip);
      window.removeEventListener('keydown', hideTip);
    };
  }, []);

  useLayoutEffect(() => {
    if (!tip || !tipElRef.current) return;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const box = tipElRef.current.getBoundingClientRect();
    const centerX = tip.rect.left + tip.rect.width / 2;
    const left = Math.max(8, Math.min(vw - box.width - 8, centerX - box.width / 2));
    const showAbove = tip.rect.bottom + box.height + 10 > vh;
    const top = showAbove
      ? Math.max(8, tip.rect.top - box.height - 6)
      : tip.rect.bottom + 6;
    setPos({ left, top });
  }, [tip]);

  if (!tip) return null;

  return (
    <div
      ref={tipElRef}
      role="tooltip"
      style={{
        left: pos ? pos.left : -9999,
        top: pos ? pos.top : -9999,
      }}
      className="fixed z-[9999] pointer-events-none w-max max-w-[min(320px,calc(100vw-16px))] px-2.5 py-1 rounded-md bg-slate-900 text-white text-[11px] font-medium leading-snug shadow-lg whitespace-normal break-words"
    >
      {tip.text}
    </div>
  );
};
