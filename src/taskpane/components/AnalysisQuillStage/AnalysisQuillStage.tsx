import * as React from "react";
import { mergeClasses } from "@fluentui/react-components";
import {
  FEATHER_PATH,
  INK_LINES,
  QUILL_ART,
  STAGE_SIZE,
  STAR_PATH,
} from "./AnalysisQuillStage.constants";
import type { AnalysisQuillStageProps } from "./AnalysisQuillStage.types";
import { useAnalysisQuillStage } from "./AnalysisQuillStage.hooks";

/** Renders the quill over a logo-style page, with the notices that float beside it. */
export function AnalysisQuillStage({ stage, label }: AnalysisQuillStageProps): React.JSX.Element {
  const classes = useAnalysisQuillStage();
  const quillMotion = { reading: classes.quillRead, writing: classes.quillWrite }[
    stage.motion as "reading" | "writing"
  ];
  const badgeWide = (stage.badge?.length ?? 0) > 2;

  return (
    <div
      className={classes.root}
      data-motion={stage.motion}
      data-testid="analysis-quill-stage"
      style={{ height: `${STAGE_SIZE.height * stage.scale}px` }}
    >
      <svg
        aria-label={label}
        className={classes.svg}
        data-testid="analysis-quill-stage-svg"
        role="img"
        style={{ transform: `scale(${stage.scale})` }}
        viewBox={`0 0 ${STAGE_SIZE.width} ${STAGE_SIZE.height}`}
        xmlns="http://www.w3.org/2000/svg"
      >
        <defs>
          <linearGradient id="analysis-quill-feather" x1="0" x2="1" y1="1" y2="0">
            <stop offset="0" stopColor={QUILL_ART.quillFrom} />
            <stop offset="1" stopColor={QUILL_ART.quillTo} />
          </linearGradient>
          <linearGradient id="analysis-quill-swoosh" x1="0" x2="1" y1="0" y2="0">
            <stop offset="0" stopColor={QUILL_ART.swooshFrom} />
            <stop offset="1" stopColor={QUILL_ART.swooshTo} />
          </linearGradient>
        </defs>
        <g transform="translate(0 14)">
          <circle cx="160" cy="114" fill={QUILL_ART.halo} r="106" />
          <path
            d="M118 40 H198 L220 62 V172 Q220 180 212 180 H118 Q110 180 110 172 V48 Q110 40 118 40 Z"
            fill={QUILL_ART.paper}
            stroke={QUILL_ART.paperStroke}
            strokeWidth="1.5"
          />
          <path d="M198 40 V56 Q198 62 204 62 H220 Z" fill={QUILL_ART.fold} />
          {INK_LINES.map((line) => (
            <rect
              fill={QUILL_ART.line}
              height="4"
              key={line.y}
              rx="2"
              width={line.length}
              x="128"
              y={line.y - 2}
            />
          ))}
          {stage.ink &&
            INK_LINES.map((line, index) => (
              <path
                className={[classes.ink0, classes.ink1, classes.ink2, classes.ink3][index]}
                d={`M128 ${line.y} H${128 + line.length}`}
                data-testid="analysis-quill-ink"
                fill="none"
                key={line.y}
                stroke={QUILL_ART.ink}
                strokeDasharray={line.length}
                strokeDashoffset={line.length}
                strokeLinecap="round"
                strokeWidth="4"
              />
            ))}
          {stage.marks.map((mark) => (
            <rect
              className={classes.mark}
              data-testid="analysis-quill-mark"
              fill={mark.tone === "marked" ? QUILL_ART.ink : QUILL_ART.amber}
              height="4"
              key={`${mark.x}-${mark.y}`}
              rx="2"
              width={mark.width}
              x={mark.x}
              y={mark.y}
            />
          ))}
          {stage.band && (
            <rect
              className={classes.band}
              data-testid="analysis-quill-band"
              fill={QUILL_ART.line}
              height="14"
              opacity="0.7"
              rx="4"
              width="86"
              x="120"
              y="75"
            />
          )}
          {stage.sweep && (
            <rect
              className={classes.sweep}
              data-testid="analysis-quill-sweep"
              fill={QUILL_ART.ink}
              height="3"
              opacity="0.5"
              rx="1.5"
              width="102"
              x="114"
              y="46"
            />
          )}
          <path
            d="M60 198 C 118 182, 196 206, 250 186"
            fill="none"
            stroke="url(#analysis-quill-swoosh)"
            strokeLinecap="round"
            strokeWidth="3"
          />
          <g transform="translate(238 74)">
            <path
              className={stage.motion === "writing" ? undefined : classes.twinkle}
              d={STAR_PATH}
              data-testid="analysis-quill-corner-star"
              fill={QUILL_ART.ink}
              transform="scale(.6)"
            />
          </g>
          {stage.badge !== null && (
            <g>
              <rect
                fill={QUILL_ART.ink}
                height="24"
                rx="12"
                width={badgeWide ? 46 : 28}
                x={badgeWide ? 182 : 196}
                y="160"
              />
              <text
                data-testid="analysis-quill-badge"
                fill={QUILL_ART.paper}
                fontFamily="Segoe UI, sans-serif"
                fontSize="12"
                fontWeight="700"
                textAnchor="middle"
                x={badgeWide ? 205 : 210}
                y="176.5"
              >
                {stage.badge}
              </text>
            </g>
          )}
          <g
            className={mergeClasses(classes.quill, quillMotion)}
            data-testid="analysis-quill"
            style={{ transform: `translate(${stage.quill.x}px, ${stage.quill.y}px)` }}
          >
            <g
              className={stage.motion === "writing" ? undefined : classes.bob}
              data-testid="analysis-quill-sway"
            >
              <g transform="scale(.82)">
                <path d={FEATHER_PATH} fill="url(#analysis-quill-feather)" />
                <path
                  d="M1 -1 C 18 -36, 44 -74, 84 -108"
                  fill="none"
                  opacity=".85"
                  stroke={QUILL_ART.paper}
                  strokeLinecap="round"
                  strokeWidth="1.6"
                />
              </g>
              <path className={classes.twinkle} d={STAR_PATH} fill={QUILL_ART.amber} />
            </g>
          </g>
        </g>
      </svg>
      {stage.toast !== null && (
        <div className={classes.toastAnchor} aria-hidden="true">
          <div
            className={classes.toast}
            data-testid="analysis-quill-toast"
            key={stage.toast.key}
          >
            <span className={classes.toastDot} />
            {stage.toast.text}
          </div>
        </div>
      )}
      {stage.profileNote !== null && (
        <div className={classes.profileNote} data-testid="analysis-quill-profile">
          <span className={classes.profileDot} />
          {stage.profileNote}
        </div>
      )}
    </div>
  );
}
