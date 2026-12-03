/**
 * The CosecScribe mark: four lines of minutes on a navy tile. Added by
 * CosecScribe (not part of upstream GenOffice; Apache-2.0, see LICENSE and NOTICE).
 */
export function CosecMark({ size = 22 }: { size?: number }): React.JSX.Element {
  return (
    <svg width={size} height={size} viewBox="0 0 160 160" aria-hidden="true">
      <rect width="160" height="160" rx="32" fill="#0D1B2A" />
      {[
        [61.5, 38, 37],
        [44.5, 62, 71],
        [38.5, 86, 83],
        [57, 110, 46],
      ].map(([x, y, w]) => (
        <rect key={y} x={x} y={y} width={w} height="12" rx="6" fill="#fff" />
      ))}
    </svg>
  )
}
