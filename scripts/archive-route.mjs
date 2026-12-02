// The loopback registry in test-update.mjs serves tarballs by version. Prerelease
// versions contain letters and dashes, so a digits-and-dots-only pattern would
// answer 404 and break the update chain for alpha/beta builds.
export function archiveVersion(route) {
  return /^\/tarballs\/(.+)\.tgz$/u.exec(route)?.[1]
}
