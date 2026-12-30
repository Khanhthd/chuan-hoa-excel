/** Adds decimals exactly (0.1 + 0.2 = 0.3), as amounts must be. Rounds only the final result. */
export function sumDecimals(values: number[]): number {
  const byScale = new Map<number, bigint>();
  for (const value of values) {
    const [mantissa = "0", exponent = "0"] = String(value).split("e");
    const [whole = "0", fraction = ""] = mantissa.split(".");
    let digits = BigInt(whole + fraction);
    let scale = fraction.length - Number(exponent);
    if (scale < 0) {
      digits *= 10n ** BigInt(-scale);
      scale = 0;
    }
    byScale.set(scale, (byScale.get(scale) ?? 0n) + digits);
  }
  const scale = Math.max(0, ...byScale.keys());
  let total = 0n;
  for (const [key, digits] of byScale) total += digits * 10n ** BigInt(scale - key);
  return Number(`${total}e-${scale}`);
}
