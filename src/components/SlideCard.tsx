import React from "react";
import { MergedSlide } from "../types";

interface SlideCardProps {
  slide: MergedSlide;
  totalSlides: number;
  outputFormat: "pptx" | "pdf";
}

export const SlideCard: React.FC<SlideCardProps> = ({ slide, totalSlides, outputFormat }) => {
  const isPdfSource = slide.sourceType === "pdf";

  if (slide.previewImageUrl) {
    return (
      <div
        id={`slide-card-${slide.number}`}
        className="w-full flex flex-col gap-3 select-none"
      >
        <div className="w-full bg-[#070B13] border border-slate-800 rounded-xl overflow-hidden flex items-center justify-center min-h-[280px] md:min-h-[420px] max-h-[540px] p-3">
          <img
            src={slide.previewImageUrl}
            alt={slide.title}
            className="max-w-full max-h-[510px] w-auto h-auto object-contain rounded-md shadow-md"
          />
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-400 font-mono tabular-nums">
          <div className="flex items-center gap-2 min-w-0">
            <span className={isPdfSource ? "text-rose-400 font-medium" : "text-amber-400 font-medium"}>
              {isPdfSource ? "PDF" : "PPTX"}
            </span>
            <span aria-hidden="true">·</span>
            <span className="truncate max-w-[320px] sm:max-w-[480px] text-slate-300">
              {slide.sourceFile}
            </span>
          </div>
          <span>
            {outputFormat === "pdf" ? "Page" : "Slide"} {slide.number} of {totalSlides}
          </span>
        </div>
      </div>
    );
  }

  return (
    <div
      id={`slide-card-${slide.number}`}
      className="flex flex-col justify-between w-full aspect-[16/9] bg-[#0F172A] border border-slate-800 rounded-xl p-8 relative overflow-hidden shrink-0 select-none"
    >
      <div className="flex-grow flex flex-col justify-start">
        <h3 className="text-xl md:text-2xl font-bold text-slate-100 mb-5 border-b border-slate-800 pb-3 tracking-tight">
          {slide.title}
        </h3>

        <div className="space-y-3 overflow-y-auto max-h-[60%] text-slate-300 text-sm md:text-base leading-relaxed pr-1">
          {slide.content.length > 0 ? (
            slide.content.map((bullet, idx) => (
              <p key={idx} className="relative pl-5 flex items-start">
                <span className="absolute left-0 text-sky-400 font-bold leading-none">•</span>
                <span className="break-words">{bullet}</span>
              </p>
            ))
          ) : (
            <p className="text-slate-400 italic text-sm">
              {slide.fullText || "Visual slide content"}
            </p>
          )}
        </div>
      </div>

      <div className="flex justify-between items-center text-xs text-slate-400 font-mono tabular-nums border-t border-slate-800 pt-3">
        <span>
          {isPdfSource ? "PDF" : "PPTX"} · {slide.sourceFile}
        </span>
        <span>
          {outputFormat === "pdf" ? "Page" : "Slide"} {slide.number} of {totalSlides}
        </span>
      </div>
    </div>
  );
};
