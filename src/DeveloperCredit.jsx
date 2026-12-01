import { useState } from "react";
import { ArrowUpRight, Sparkles } from "lucide-react";

export default function DeveloperCredit() {
  const [replay, setReplay] = useState(0);
  return (
    <footer className="developer-credit" aria-label="Phát triển bởi Dũng CA">
      <div className="credit-monogram" aria-hidden="true"><span className="credit-initials">CA</span><Sparkles className="credit-sparkle" size={13} /></div>
      <div className="credit-copy"><span className="credit-label">Phát triển bởi</span><strong className="credit-name" key={replay}>Dũng <span>CA</span></strong></div>
      <button type="button" className="credit-replay" aria-label="Hiệu ứng Dũng CA" title="Hiệu ứng Dũng CA" onClick={() => setReplay((value) => value + 1)}><ArrowUpRight size={18} aria-hidden="true" /></button>
      <span className="credit-caption">Chỉn chu từng kỳ đối soát</span>
    </footer>
  );
}
