/**
 * QuickXorHash, the hash OneDrive for work and SharePoint keep for every file, from Microsoft's
 * published description: each byte is XORed into a 160-bit ring at a position 11 bits further on
 * than the byte before it, then the length, as 64 bits little-endian, is XORed into the last
 * 8 bytes. The answer is the 20 bytes in base64.
 */
export function quickXorHash(bytes: Uint8Array): string {
  const ring = new Uint8Array(20);
  for (let index = 0; index < bytes.length; index++) {
    const bit = ((index % 160) * 11) % 160;
    const at = bit >> 3;
    const shifted = bytes[index]! << (bit & 7);
    ring[at]! ^= shifted & 0xff;
    ring[(at + 1) % 20]! ^= shifted >> 8;
  }
  let length = BigInt(bytes.length);
  for (let index = 12; index < 20; index++) {
    ring[index]! ^= Number(length & 0xffn);
    length >>= 8n;
  }
  return Buffer.from(ring).toString('base64');
}
