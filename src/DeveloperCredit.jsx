import { useState } from "react";
import { Pause, Play, Sparkles } from "lucide-react";

export default function DeveloperCredit() {
  const [paused, setPaused] = useState(false);
  return (
    <section
      className={`developer-credit${paused ? " is-paused" : ""}`}
      aria-label="Phát triển bởi Dũng CA"
    >
      <div className="credit-ambient" aria-hidden="true">
        <span /><span /><span /><span />
      </div>
      <div className="credit-monogram" aria-hidden="true">
        <span className="credit-orbit" />
        <span className="credit-orbit credit-orbit-inner" />
        <span className="credit-initials">CA</span>
        <Sparkles className="credit-sparkle" size={16} />
      </div>
      <div className="credit-copy">
        <span className="credit-label">Powered by</span>
        <strong className="credit-name" aria-label="Dũng CA">
          {Array.from("Dũng CA").map((letter, index) => (
            <span key={index} aria-hidden="true" style={{ "--letter": index }}>
              {letter === " " ? "\u00a0" : letter}
            </span>
          ))}
        </strong>
        <span className="credit-underline" aria-hidden="true" />
      </div>
      <button
        type="button"
        className="credit-motion-toggle"
        aria-label={paused ? "Bật hiệu ứng Dũng CA" : "Tạm dừng hiệu ứng Dũng CA"}
        title={paused ? "Bật hiệu ứng" : "Tạm dừng hiệu ứng"}
        aria-pressed={paused}
        onClick={() => setPaused((value) => !value)}
      >
        {paused ? <Play size={15} /> : <Pause size={15} />}
      </button>
    </section>
  );
}
