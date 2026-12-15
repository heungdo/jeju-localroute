param([string]$OutDir)
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
public static class MiniQr {
  // Byte mode, EC level M, versions 1-3 (single block)
  static readonly int[] DataCw = {0, 16, 28, 44};
  static readonly int[] EcCw   = {0, 10, 16, 26};
  static int Mul(int x, int y) { int z = 0; for (int i = 7; i >= 0; i--) { z = (z << 1) ^ ((z >> 7) * 0x11D); z ^= ((y >> i) & 1) * x; } return z & 0xFF; }
  public static int[] RsRemainder(int[] data, int degree) {
    int[] div = new int[degree]; div[degree - 1] = 1; int root = 1;
    for (int i = 0; i < degree; i++) { for (int j = 0; j < degree; j++) { div[j] = Mul(div[j], root); if (j + 1 < degree) div[j] ^= div[j + 1]; } root = Mul(root, 2); }
    int[] res = new int[degree];
    foreach (int b in data) { int f = b ^ res[0]; Array.Copy(res, 1, res, 0, degree - 1); res[degree - 1] = 0; for (int i = 0; i < degree; i++) res[i] ^= Mul(div[i], f); }
    return res;
  }
  public static int FormatBits(int ecBits, int mask) {
    int data = (ecBits << 3) | mask; int rem = data;
    for (int i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >> 9) * 0x537);
    return ((data << 10) | rem) ^ 0x5412;
  }
  static bool[,] mod; static bool[,] fn; static int size;
  static void Set(int x, int y, bool d) { mod[y, x] = d; fn[y, x] = true; }
  static void Finder(int cx, int cy) {
    for (int dy = -4; dy <= 4; dy++) for (int dx = -4; dx <= 4; dx++) {
      int x = cx + dx, y = cy + dy; if (x < 0 || y < 0 || x >= size || y >= size) continue;
      int d = Math.Max(Math.Abs(dx), Math.Abs(dy)); Set(x, y, d != 2 && d != 4);
    }
  }
  static void Align(int cx, int cy) {
    for (int dy = -2; dy <= 2; dy++) for (int dx = -2; dx <= 2; dx++) Set(cx + dx, cy + dy, Math.Max(Math.Abs(dx), Math.Abs(dy)) != 1);
  }
  static void DrawFormat(int mask) {
    int bits = FormatBits(0, mask); // M = 00
    Func<int, bool> g = i => ((bits >> i) & 1) != 0;
    for (int i = 0; i <= 5; i++) Set(8, i, g(i));
    Set(8, 7, g(6)); Set(8, 8, g(7)); Set(7, 8, g(8));
    for (int i = 9; i < 15; i++) Set(14 - i, 8, g(i));
    for (int i = 0; i < 8; i++) Set(size - 1 - i, 8, g(i));
    for (int i = 8; i < 15; i++) Set(8, size - 15 + i, g(i));
    Set(8, size - 8, true);
  }
  static bool MaskBit(int m, int x, int y) {
    switch (m) {
      case 0: return (x + y) % 2 == 0; case 1: return y % 2 == 0; case 2: return x % 3 == 0; case 3: return (x + y) % 3 == 0;
      case 4: return (x / 3 + y / 2) % 2 == 0; case 5: return x * y % 2 + x * y % 3 == 0;
      case 6: return (x * y % 2 + x * y % 3) % 2 == 0; default: return ((x + y) % 2 + x * y % 3) % 2 == 0;
    }
  }
  static int Penalty() {
    int p = 0;
    for (int pass = 0; pass < 2; pass++) for (int a = 0; a < size; a++) {
      int run = 1;
      for (int b = 1; b < size; b++) {
        bool cur = pass == 0 ? mod[a, b] : mod[b, a]; bool prev = pass == 0 ? mod[a, b - 1] : mod[b - 1, a];
        if (cur == prev) { run++; if (run == 5) p += 3; else if (run > 5) p++; } else run = 1;
      }
    }
    for (int y = 0; y < size - 1; y++) for (int x = 0; x < size - 1; x++) { bool c = mod[y, x]; if (c == mod[y, x + 1] && c == mod[y + 1, x] && c == mod[y + 1, x + 1]) p += 3; }
    int dark = 0; foreach (bool b in mod) if (b) dark++;
    int k = (Math.Abs(dark * 20 - size * size * 10) + size * size - 1) / (size * size) - 1; p += Math.Max(0, k) * 10;
    return p;
  }
  public static bool[,] Encode(string text) {
    byte[] bytes = System.Text.Encoding.UTF8.GetBytes(text);
    int ver = 0; for (int v = 1; v <= 3; v++) if (bytes.Length + 2 <= DataCw[v]) { ver = v; break; }
    if (ver == 0) throw new Exception("too long for v3-M: " + text);
    size = ver * 4 + 17;
    var bits = new List<bool>();
    Action<int, int> put = (val, n) => { for (int i = n - 1; i >= 0; i--) bits.Add(((val >> i) & 1) != 0); };
    put(4, 4); put(bytes.Length, 8); foreach (byte b in bytes) put(b, 8);
    int cap = DataCw[ver] * 8; put(0, Math.Min(4, cap - bits.Count)); while (bits.Count % 8 != 0) bits.Add(false);
    for (int pad = 0xEC; bits.Count < cap; pad ^= 0xEC ^ 0x11) put(pad, 8);
    int[] data = new int[DataCw[ver]]; for (int i = 0; i < data.Length; i++) for (int j = 0; j < 8; j++) data[i] = (data[i] << 1) | (bits[i * 8 + j] ? 1 : 0);
    int[] ec = RsRemainder(data, EcCw[ver]);
    int[] all = new int[data.Length + ec.Length]; data.CopyTo(all, 0); ec.CopyTo(all, data.Length);
    bool[,] best = null; int bestP = int.MaxValue;
    for (int m = 0; m < 8; m++) {
      mod = new bool[size, size]; fn = new bool[size, size];
      for (int i = 0; i < size; i++) { Set(6, i, i % 2 == 0); Set(i, 6, i % 2 == 0); }
      Finder(3, 3); Finder(size - 4, 3); Finder(3, size - 4);
      if (ver >= 2) Align(size - 7, size - 7);
      DrawFormat(m);
      int idx = 0;
      for (int right = size - 1; right >= 1; right -= 2) {
        if (right == 6) right = 5;
        for (int vert = 0; vert < size; vert++) for (int j = 0; j < 2; j++) {
          int x = right - j; bool up = ((right + 1) & 2) == 0; int y = up ? size - 1 - vert : vert;
          if (!fn[y, x] && idx < all.Length * 8) { mod[y, x] = ((all[idx >> 3] >> (7 - (idx & 7))) & 1) != 0; idx++; }
        }
      }
      for (int y = 0; y < size; y++) for (int x = 0; x < size; x++) if (!fn[y, x] && MaskBit(m, x, y)) mod[y, x] = !mod[y, x];
      int p = Penalty(); if (p < bestP) { bestP = p; best = (bool[,])mod.Clone(); }
    }
    return best;
  }
  public static void SavePng(string text, string path, int scale) {
    bool[,] m = Encode(text); int n = m.GetLength(0); int q = 4; int px = (n + 2 * q) * scale;
    using (var bmp = new Bitmap(px, px)) using (var g = Graphics.FromImage(bmp)) {
      g.Clear(Color.White);
      for (int y = 0; y < n; y++) for (int x = 0; x < n; x++) if (m[y, x]) g.FillRectangle(Brushes.Black, (x + q) * scale, (y + q) * scale, scale, scale);
      bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
    }
  }
}
'@
# self-tests: known RS vector (HELLO WORLD 1-M) and format bits (L mask 0)
$rs = [MiniQr]::RsRemainder([int[]](32,91,11,120,209,114,220,77,67,64,236,17,236,17,236,17), 10) -join ','
"RS test: $rs  (expect 196,35,39,119,235,215,231,226,93,23)"
"Format L/0: " + [Convert]::ToString([MiniQr]::FormatBits(1, 0), 2) + "  (expect 111011111000100)"
New-Item -ItemType Directory -Force $OutDir | Out-Null
$places = [ordered]@{ apbaengdi=10591316; sinseol=7972099; ojo=8016700; haenyeochon=16525337; chunja=8548114; gongcheonpo=8204729; sambo=11486940; negeori=9733194; deokseung=2080847055; budu=9025009; hallim=22893211; myeongni=131995276 }
foreach ($k in $places.Keys) { [MiniQr]::SavePng("https://place.map.kakao.com/$($places[$k])", (Join-Path $OutDir "$k.png"), 10) }
"made " + (Get-ChildItem $OutDir -Filter *.png).Count + " QR codes"
