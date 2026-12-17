/* eslint-disable max-classes-per-file */
// Guards against zip bombs / unbounded decompression when reading archives.
const MiB = 1024 * 1024;

const DEFAULT_LIMITS = {
  maxInputSize: 512 * MiB, // compressed archive size in bytes
  maxEntries: 10000, // number of entries in the archive
  maxEntrySize: 256 * MiB, // uncompressed bytes of any single entry
  maxTotalSize: 1024 * MiB, // uncompressed bytes of all entries together
  maxCompressionRatio: 250, // uncompressed / compressed, for entries above minRatioSize
  minRatioSize: 16 * MiB, // entries smaller than this are exempt from the ratio check
};

class ZipLimitError extends Error {
  constructor(message) {
    super(message);
    this.name = 'ZipLimitError';
  }
}

// A limit of null or Infinity disables that limit
function resolveLimits(overrides) {
  const limits = {...DEFAULT_LIMITS};
  if (overrides) {
    Object.keys(DEFAULT_LIMITS).forEach(key => {
      if (key in overrides) {
        limits[key] = overrides[key] == null ? Infinity : overrides[key];
      }
    });
  }
  return limits;
}

function checkInputSize(size, limits) {
  if (size > limits.maxInputSize) {
    throw new ZipLimitError(
      `Archive is ${size} bytes, exceeding the maximum input size of ${limits.maxInputSize} bytes`
    );
  }
}

function declaredSize(entry) {
  return (entry._data && entry._data.uncompressedSize) || 0;
}

function compressedSize(entry) {
  return (entry._data && entry._data.compressedSize) || 0;
}

class ZipLimitGuard {
  constructor(zip, limits) {
    this.limits = limits;
    this.total = 0;
    const entries = Object.values(zip.files).filter(entry => !entry.dir);
    if (entries.length > limits.maxEntries) {
      throw new ZipLimitError(
        `Archive has ${entries.length} entries, exceeding the maximum of ${limits.maxEntries}`
      );
    }
    // declared sizes are attacker controlled: pre-check them cheaply, enforce again while inflating
    let declaredTotal = 0;
    entries.forEach(entry => {
      const declared = declaredSize(entry);
      this._checkEntry(entry, declared, compressedSize(entry));
      declaredTotal += declared;
      if (declaredTotal > limits.maxTotalSize) {
        throw new ZipLimitError(
          `Archive declares more than ${limits.maxTotalSize} bytes of uncompressed data`
        );
      }
    });
  }

  _checkEntry(entry, size, compressed) {
    const {limits} = this;
    if (size > limits.maxEntrySize) {
      throw new ZipLimitError(
        `Archive entry "${entry.name}" exceeds the maximum uncompressed size of ${limits.maxEntrySize} bytes`
      );
    }
    if (size >= limits.minRatioSize && size / Math.max(compressed, 1) > limits.maxCompressionRatio) {
      throw new ZipLimitError(
        `Archive entry "${entry.name}" exceeds the maximum compression ratio of ${limits.maxCompressionRatio}`
      );
    }
  }

  // Inflate an entry into a Buffer, aborting as soon as a limit is crossed
  read(entry) {
    const {limits} = this;
    const declared = declaredSize(entry);
    const compressed = compressedSize(entry);
    return new Promise((resolve, reject) => {
      const chunks = [];
      let size = 0;
      const helper = entry.internalStream('uint8array');
      helper
        .on('data', chunk => {
          size += chunk.length;
          this.total += chunk.length;
          try {
            if (size > declared) {
              throw new ZipLimitError(
                `Archive entry "${entry.name}" is larger than its declared size of ${declared} bytes`
              );
            }
            this._checkEntry(entry, size, compressed);
            if (this.total > limits.maxTotalSize) {
              throw new ZipLimitError(
                `Archive exceeds the maximum total uncompressed size of ${limits.maxTotalSize} bytes`
              );
            }
          } catch (error) {
            helper.pause();
            reject(error);
            return;
          }
          chunks.push(chunk);
        })
        .on('error', reject)
        .on('end', () => resolve(Buffer.concat(chunks)))
        .resume();
    });
  }
}

module.exports = {DEFAULT_LIMITS, ZipLimitError, resolveLimits, checkInputSize, ZipLimitGuard};
