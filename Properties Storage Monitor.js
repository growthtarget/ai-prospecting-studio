const PROPERTIES_LIMIT_BYTES = 500 * 1024; // 500 KB per store
const PROPERTY_VALUE_WARN_BYTES = 8.5 * 1024;
const PROPERTY_VALUE_MAX_BYTES = 9 * 1024; // 9 KB per value

function checkPropertiesStorage(options) {
  const opts = Object.assign({
    pruneThresholdPct: 70,
    dryRun: true,
    minLogBytes: 1024, // Only log individual keys >= 1 KB (0 to log all)
    logTopKeys: 5
  }, options || {});

  const stores = [
    { name: 'Script', service: PropertiesService.getScriptProperties() },
    { name: 'User', service: PropertiesService.getUserProperties() },
    { name: 'Document', service: PropertiesService.getDocumentProperties() }
  ];

  const now = Date.now();

  for (const { name, service } of stores) {
    if (name === 'Document' && !service) continue;

    let properties;
    try {
      properties = service.getProperties();
    } catch (err) {
      Logger.log(`===== ${name} Properties ===== (unavailable: ${err.message})`);
      continue;
    }

    const keys = Object.keys(properties);
    let totalBytes = 0;
    const details = [];

    for (const key of keys) {
      const rawVal = properties[key] == null ? '' : String(properties[key]);
      const keyBytes = utf8Bytes_(key);
      const valBytes = utf8Bytes_(rawVal);
      totalBytes += keyBytes + valBytes;

      const expiresAt = parseExpiryMs_(rawVal);
      details.push({
        key,
        valBytes,
        isExpired: expiresAt !== null && expiresAt <= now,
        overWarn: valBytes >= PROPERTY_VALUE_WARN_BYTES,
        overMax: valBytes > PROPERTY_VALUE_MAX_BYTES
      });
    }

    const pct = (totalBytes / PROPERTIES_LIMIT_BYTES) * 100;
    const remainingKB = ((PROPERTIES_LIMIT_BYTES - totalBytes) / 1024).toFixed(2);

    Logger.log(`===== ${name} Properties =====`);
    Logger.log(`Number of properties: ${keys.length}`);
    Logger.log(`Storage used: ${(totalBytes / 1024).toFixed(2)} KB`);
    Logger.log(`Storage percentage: ${pct.toFixed(2)}%`);
    Logger.log(`Remaining: ${remainingKB} KB`);

    const oversized = details.filter((d) => d.overWarn);
    if (oversized.length > 0) {
      Logger.log(
        'Near/over 9 KB values: ' +
        oversized.map((d) => `${d.key}=${(d.valBytes / 1024).toFixed(2)} KB${d.overMax ? '[MAX]' : ''}`).join(', ')
      );
    }

    if (pct >= opts.pruneThresholdPct) {
      const expiredKeys = details.filter((d) => d.isExpired).map((d) => d.key);
      if (expiredKeys.length > 0) {
        if (!opts.dryRun) {
          expiredKeys.forEach((k) => service.deleteProperty(k));
        }
        Logger.log(`${opts.dryRun ? '[DRY RUN] Would prune' : 'Pruned'} ${expiredKeys.length} expired keys`);
      }
    }

    const notableKeys = details
      .filter((d) => d.valBytes >= opts.minLogBytes || d.isExpired)
      .sort((a, b) => b.valBytes - a.valBytes)
      .slice(0, opts.logTopKeys);

    notableKeys.forEach((d) => {
      Logger.log(`  ${d.key}: ${d.valBytes} B${d.isExpired ? ' [EXPIRED]' : ''}`);
    });
  }
}

function setExpiringProperty(store, key, value, ttlMs) {
  store.setProperty(key, JSON.stringify({ value, expiresAt: Date.now() + ttlMs }));
}

function parseExpiryMs_(rawVal) {
  if (!rawVal || rawVal[0] !== '{') return null;
  try {
    const parsed = JSON.parse(rawVal);
    return typeof parsed.expiresAt === 'number' ? parsed.expiresAt : null;
  } catch (e) {
    return null;
  }
}

function utf8Bytes_(str) {
  return Utilities.newBlob(str, 'UTF-8').getBytes().length;
}