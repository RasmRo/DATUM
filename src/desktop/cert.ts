/**
 * Self-signed HTTPS certificate for `https://localhost`, generated with
 * node:crypto alone (no OpenSSL needed).
 *
 * Office only loads add-ins over HTTPS, so DATUM Desktop serves its task pane
 * with this certificate and the installer adds it to the user's trusted
 * certificates. It is a leaf certificate (not a CA): it can't be used to sign
 * certificates for other sites, so trusting it only affects localhost.
 */
import { createHash, generateKeyPairSync, randomBytes, sign, X509Certificate } from 'node:crypto';

/** Common name shown in certificate stores; also used to find it again. */
export const CERT_NAME = 'DATUM Desktop localhost';

/** Validity in days; Apple rejects TLS server certificates valid for longer than 825. */
const DAYS = 800;

/** A PEM-encoded certificate and private key. */
export interface CertPair {
  cert: string;
  key: string;
}

// ------------------------------------------------------------ minimal DER

function len(n: number): Buffer {
  if (n < 0x80) return Buffer.from([n]);
  const bytes: number[] = [];
  for (let v = n; v > 0; v = Math.floor(v / 256)) bytes.unshift(v & 0xff);
  return Buffer.from([0x80 | bytes.length, ...bytes]);
}

function tlv(tag: number, ...parts: Buffer[]): Buffer {
  const body = Buffer.concat(parts);
  return Buffer.concat([Buffer.from([tag]), len(body.length), body]);
}

const seq = (...parts: Buffer[]) => tlv(0x30, ...parts);
const set = (...parts: Buffer[]) => tlv(0x31, ...parts);
const utf8 = (s: string) => tlv(0x0c, Buffer.from(s, 'utf8'));
const octets = (b: Buffer) => tlv(0x04, b);
const NULL = tlv(0x05);

function oid(dotted: string): Buffer {
  const [a, b, ...rest] = dotted.split('.').map(Number);
  const bytes = [40 * a + b];
  for (const n of rest) {
    const enc = [n & 0x7f];
    for (let v = Math.floor(n / 128); v > 0; v = Math.floor(v / 128)) enc.unshift((v & 0x7f) | 0x80);
    bytes.push(...enc);
  }
  return tlv(0x06, Buffer.from(bytes));
}

/** Non-negative INTEGER from big-endian bytes. */
function int(bytes: Buffer): Buffer {
  let b = bytes;
  while (b.length > 1 && b[0] === 0 && !(b[1] & 0x80)) b = b.subarray(1);
  return tlv(0x02, b[0] & 0x80 ? Buffer.concat([Buffer.from([0]), b]) : b);
}

/** UTCTime before 2050, GeneralizedTime after (RFC 5280). */
function time(d: Date): Buffer {
  const iso = d.toISOString().replace(/[-:T]/g, '').slice(0, 14);
  return d.getUTCFullYear() < 2050 ? tlv(0x17, Buffer.from(`${iso.slice(2)}Z`)) : tlv(0x18, Buffer.from(`${iso}Z`));
}

function extension(id: string, critical: boolean, value: Buffer): Buffer {
  return seq(oid(id), ...(critical ? [tlv(0x01, Buffer.from([0xff]))] : []), octets(value));
}

// ------------------------------------------------------------ certificate

/**
 * Creates a self-signed certificate for `localhost` and `127.0.0.1`.
 *
 * Args:
 *   now: Start of validity (for tests).
 *
 * Returns:
 *   The certificate and its RSA private key, PEM-encoded.
 */
export function createCert(now = new Date()): CertPair {
  const { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const spki = publicKey.export({ type: 'spki', format: 'der' });
  const name = seq(set(seq(oid('2.5.4.10'), utf8('DATUM'))), set(seq(oid('2.5.4.3'), utf8(CERT_NAME))));
  const sha256Rsa = seq(oid('1.2.840.113549.1.1.11'), NULL);
  const serial = randomBytes(16);
  serial[0] &= 0x7f;
  const notBefore = new Date(now.getTime() - 86_400_000);
  const notAfter = new Date(now.getTime() + DAYS * 86_400_000);
  const extensions = [
    // subjectAltName: DNS localhost, IP 127.0.0.1
    extension('2.5.29.17', false, seq(tlv(0x82, Buffer.from('localhost')), tlv(0x87, Buffer.from([127, 0, 0, 1])))),
    // basicConstraints: not a CA, so it can't sign certificates for other sites
    extension('2.5.29.19', true, seq()),
    // keyUsage: digitalSignature, keyEncipherment
    extension('2.5.29.15', true, tlv(0x03, Buffer.from([5, 0xa0]))),
    // extendedKeyUsage: serverAuth
    extension('2.5.29.37', false, seq(oid('1.3.6.1.5.5.7.3.1'))),
    // subjectKeyIdentifier
    extension('2.5.29.14', false, octets(createHash('sha1').update(spki).digest())),
  ];
  const tbs = seq(
    tlv(0xa0, int(Buffer.from([2]))),
    int(serial),
    sha256Rsa,
    name,
    seq(time(notBefore), time(notAfter)),
    name,
    spki,
    tlv(0xa3, seq(...extensions)),
  );
  const signature = sign('sha256', tbs, privateKey);
  const der = seq(tbs, sha256Rsa, tlv(0x03, Buffer.concat([Buffer.from([0]), signature])));
  const pem = `-----BEGIN CERTIFICATE-----\n${der.toString('base64').replace(/.{64}/g, '$&\n').replace(/\n?$/, '\n')}-----END CERTIFICATE-----\n`;
  return { cert: pem, key: privateKey.export({ type: 'pkcs8', format: 'pem' }) as string };
}

/**
 * Whether a certificate should be replaced: unreadable, not for localhost,
 * or expiring within 30 days.
 *
 * Args:
 *   pem: PEM-encoded certificate.
 *   now: Current time (for tests).
 */
export function needsRenewal(pem: string, now = new Date()): boolean {
  try {
    const x = new X509Certificate(pem);
    return !x.checkHost('localhost') || Date.parse(x.validTo) - now.getTime() < 30 * 86_400_000;
  } catch {
    return true;
  }
}

/** SHA-1 thumbprint as Windows shows it (upper-case hex), used to remove the certificate. */
export function thumbprint(pem: string): string {
  return new X509Certificate(pem).fingerprint.replace(/:/g, '');
}
