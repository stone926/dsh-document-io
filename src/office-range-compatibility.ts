interface RangeHostRuntime { node?: string; platform?: string; arch?: string }

export const RANGE_RUNTIME_POLICY = Object.freeze({
  schemaVersion: 4,
  arch: 'x64', platforms: Object.freeze(['win32', 'linux']),
  node: Object.freeze({ minimum: Object.freeze({ major: 24, minor: 15, patch: 0 }) }),
});

export function checkRangeRuntime({ node, platform, arch }: RangeHostRuntime = { node: process.version, platform: process.platform, arch: process.arch }) {
  const actual = { node, platform, arch };
  const mismatches: string[] = [];
  if (arch !== RANGE_RUNTIME_POLICY.arch) mismatches.push('arch');
  if (!RANGE_RUNTIME_POLICY.platforms.some(target => target === platform)) mismatches.push('platform');
  const match = typeof node === 'string' ? /^v(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/.exec(node) : null;
  const version = match && match[0] === node ? match.slice(1).map(Number) : [];
  const minimum = RANGE_RUNTIME_POLICY.node.minimum;
  if (version.length !== 3 || !version.every(Number.isSafeInteger) || version[0]! < minimum.major ||
    (version[0] === minimum.major && (version[1]! < minimum.minor ||
      (version[1] === minimum.minor && version[2]! < minimum.patch)))) mismatches.push('node');
  return { supported: mismatches.length === 0, policy: RANGE_RUNTIME_POLICY, actual, mismatches };
}
