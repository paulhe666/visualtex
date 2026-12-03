// Fetches pinned NuGet packages and extracts pinned files from them (prepare_onnxruntime.mjs). The same file is in
// apps/windows/scripts and apps/macos/scripts. A .nupkg is a zip; the entries are read with Node's zlib, so the
// result does not depend on the unzip tools of the build machine.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { closeSync, existsSync, mkdirSync, openSync, readSync, renameSync, rmSync, statSync, writeFileSync, createReadStream } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import process from "node:process";
import { inflateRawSync } from "node:zlib";

async function sha256File(path) {
  const hash = createHash("sha256");
  await new Promise((resolvePromise, reject) => {
    createReadStream(path)
      .on("data", (chunk) => hash.update(chunk))
      .on("end", resolvePromise)
      .on("error", reject);
  });
  return hash.digest("hex");
}

async function matches(path, size, sha256) {
  return existsSync(path) && statSync(path).size === size && (await sha256File(path)) === sha256;
}

function curlExecutable() {
  if (process.platform === "win32" && process.env.SystemRoot) {
    const system = join(process.env.SystemRoot, "System32", "curl.exe");
    if (existsSync(system)) return system;
  }
  return "curl";
}

function download(url, destination) {
  const proxy = process.env.HTTPS_PROXY || process.env.https_proxy || process.env.ALL_PROXY || process.env.all_proxy;
  const args = ["--fail", "--location", "--silent", "--show-error", "--retry", "3", "--connect-timeout", "30", "--output", destination];
  if (proxy) args.push("--proxy", proxy);
  args.push(url);
  console.log(`Downloading ${url}${proxy ? ` (proxy ${proxy})` : ""}`);
  const result = spawnSync(curlExecutable(), args, { stdio: "inherit", shell: false });
  if (result.error) throw new Error(`curl could not be started: ${result.error.message}`);
  if (result.status !== 0) throw new Error(`Download failed (curl exit ${result.status}): ${url}`);
}

function readAt(fd, position, length) {
  const buffer = Buffer.alloc(length);
  let done = 0;
  while (done < length) {
    const count = readSync(fd, buffer, done, length - done, position + done);
    if (count === 0) throw new Error("Unexpected end of the zip file");
    done += count;
  }
  return buffer;
}

// The central directory of a zip (no zip64: NuGet packages here are far below 4 GB).
function zipEntries(fd, fileSize) {
  const tailLength = Math.min(fileSize, 22 + 0xffff);
  const tail = readAt(fd, fileSize - tailLength, tailLength);
  let end = -1;
  for (let index = tail.length - 22; index >= 0; index -= 1) {
    if (tail.readUInt32LE(index) === 0x06054b50) {
      end = index;
      break;
    }
  }
  if (end < 0) throw new Error("Not a zip file (no end of central directory)");
  const count = tail.readUInt16LE(end + 10);
  const directorySize = tail.readUInt32LE(end + 12);
  const directoryOffset = tail.readUInt32LE(end + 16);
  if (directoryOffset === 0xffffffff || count === 0xffff) throw new Error("zip64 packages are not supported");
  const directory = readAt(fd, directoryOffset, directorySize);
  const entries = new Map();
  let offset = 0;
  for (let index = 0; index < count; index += 1) {
    if (directory.readUInt32LE(offset) !== 0x02014b50) throw new Error("Damaged zip central directory");
    const method = directory.readUInt16LE(offset + 10);
    const compressedSize = directory.readUInt32LE(offset + 20);
    const size = directory.readUInt32LE(offset + 24);
    const nameLength = directory.readUInt16LE(offset + 28);
    const extraLength = directory.readUInt16LE(offset + 30);
    const commentLength = directory.readUInt16LE(offset + 32);
    const localOffset = directory.readUInt32LE(offset + 42);
    const name = directory.subarray(offset + 46, offset + 46 + nameLength).toString("utf8");
    entries.set(name, { method, compressedSize, size, localOffset });
    offset += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

function extractEntry(fd, entry) {
  const local = readAt(fd, entry.localOffset, 30);
  if (local.readUInt32LE(0) !== 0x04034b50) throw new Error("Damaged zip local header");
  const dataOffset = entry.localOffset + 30 + local.readUInt16LE(26) + local.readUInt16LE(28);
  const data = readAt(fd, dataOffset, entry.compressedSize);
  if (entry.method === 0) return data;
  if (entry.method === 8) return inflateRawSync(data);
  throw new Error(`Unsupported zip compression method ${entry.method}`);
}

/**
 * packages: [{ id, version, size, sha256, files: [{ entry, name, size, sha256 }] }]; the files go to `out`.
 */
export async function prepareNuGetFiles({ packages, out, cache }) {
  const cacheRoot = cache ?? join(tmpdir(), "VisualTeXBuildCache", "onnxruntime");
  mkdirSync(out, { recursive: true });
  for (const pkg of packages) {
    const pending = [];
    for (const file of pkg.files) {
      if (await matches(join(out, file.name), file.size, file.sha256)) {
        console.log(`${file.name}: up to date`);
      } else {
        pending.push(file);
      }
    }
    if (pending.length === 0) continue;

    mkdirSync(cacheRoot, { recursive: true });
    const nupkg = join(cacheRoot, `${pkg.id}.${pkg.version}.nupkg`);
    if (!(await matches(nupkg, pkg.size, pkg.sha256))) {
      const part = `${nupkg}.part`;
      rmSync(part, { force: true });
      download(`https://api.nuget.org/v3-flatcontainer/${pkg.id}/${pkg.version}/${pkg.id}.${pkg.version}.nupkg`, part);
      const size = statSync(part).size;
      const sha256 = await sha256File(part);
      if (size !== pkg.size || sha256 !== pkg.sha256) {
        rmSync(part, { force: true });
        throw new Error(`${pkg.id} ${pkg.version}: got ${size} bytes, SHA-256 ${sha256}; expected ${pkg.size} bytes, ${pkg.sha256}`);
      }
      renameSync(part, nupkg);
    }

    const fd = openSync(nupkg, "r");
    try {
      const entries = zipEntries(fd, statSync(nupkg).size);
      for (const file of pending) {
        const entry = entries.get(file.entry);
        if (!entry) throw new Error(`${pkg.id} ${pkg.version} has no ${file.entry}`);
        const data = extractEntry(fd, entry);
        const sha256 = createHash("sha256").update(data).digest("hex");
        if (data.length !== file.size || sha256 !== file.sha256) {
          throw new Error(`${file.entry}: got ${data.length} bytes, SHA-256 ${sha256}; expected ${file.size} bytes, ${file.sha256}`);
        }
        const target = join(out, file.name);
        const temporary = `${target}.tmp`;
        writeFileSync(temporary, data);
        renameSync(temporary, target);
        console.log(`${file.name}: extracted from ${pkg.id} ${pkg.version} (${data.length} bytes, SHA-256 ${sha256})`);
      }
    } finally {
      closeSync(fd);
    }
  }
}
