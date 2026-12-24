//! JPEG segment boundaries and Huffman scan coverage (ITU-T T.81, Annexes B and F).
//! Skip coefficient magnitudes. A forged EOI must not make a partial row complete.

fn segment<'a>(input: &mut &'a [u8]) -> Option<(u8, &'a [u8])> {
    let mut tail = input.strip_prefix(&[0xff])?;
    while let Some(rest) = tail.strip_prefix(&[0xff]) {
        tail = rest;
    }
    let (&tag, tail) = tail.split_first()?;
    if tag == 0xd9 || tag == 1 {
        *input = tail;
        return Some((tag, &[]));
    }
    let n = usize::from(u16::from_be_bytes(tail.get(..2)?.try_into().ok()?));
    let (body, rest) = tail.split_at_checked(n)?;
    *input = rest;
    Some((tag, body.get(2..)?))
}

fn size(frame: &[u8]) -> Option<[u32; 2]> {
    let [_, h0, h1, w0, w1, n, ..] = *frame else {
        return None;
    };
    (n > 0 && frame.len() == 6 + 3 * usize::from(n)).then(|| {
        [
            u32::from(u16::from_be_bytes([w0, w1])),
            u32::from(u16::from_be_bytes([h0, h1])),
        ]
    })
}

pub(super) fn dimensions(data: &[u8]) -> Option<[u32; 2]> {
    let mut input = data.strip_prefix(&[0xff, 0xd8])?;
    loop {
        let (tag, body) = segment(&mut input)?;
        match tag {
            0xc0..=0xc2 => return size(body),
            0xd9 | 0xda => return None,
            _ => {},
        }
    }
}

pub(super) fn check(data: &[u8]) -> Option<()> {
    let mut input = data.strip_prefix(&[0xff, 0xd8])?;
    let mut frame = &[][..];
    let mut tables = [&[][..]; 8];
    let mut restart = 0;
    let mut scanned = false;
    loop {
        let (tag, mut body) = segment(&mut input)?;
        match tag {
            0xc0..=0xc2 => frame = body,
            0xc4 => {
                while let Some((&id, rest)) = body.split_first() {
                    let count = rest
                        .get(..16)?
                        .iter()
                        .map(|&v| usize::from(v))
                        .sum::<usize>();
                    if id & !0x13 != 0 || count > 256 {
                        return None;
                    }
                    let index = usize::from(id & 3) + if id >= 16 { 4 } else { 0 };
                    (tables[index], body) = rest.split_at_checked(16 + count)?;
                }
            },
            0xdd => restart = u32::from(u16::from_be_bytes(body.try_into().ok()?)),
            0xda => {
                let (&n, params) = body.split_first()?;
                if n == 0 || params.len() != usize::from(n) * 2 + 3 {
                    return None;
                }
                let scan = &params[params.len() - 3..];
                if scan[0] == 0 && scan[2] >> 4 == 0 {
                    let mut bits = Bits {
                        input,
                        byte: 0,
                        left: 0,
                    };
                    bits.scan(frame, params, &tables, restart)?;
                    input = bits.input;
                    scanned = true;
                } else {
                    // Progressive refinement scans need earlier coefficients.
                    // Walk the escaped scan bytes, skipping restart markers.
                    if !scanned {
                        return None;
                    }
                    loop {
                        let pos = input.iter().position(|&b| b == 0xff)?;
                        input = &input[pos..];
                        if !matches!(*input.get(1)?, 0 | 0xd0..=0xd7) {
                            break;
                        }
                        input = &input[2..];
                    }
                }
            },
            0xd9 => return scanned.then_some(()),
            _ => {},
        }
    }
}

struct Bits<'a> {
    input: &'a [u8],
    byte: u8,
    left: u8,
}

impl Bits<'_> {
    fn skip(&mut self, mut n: u8) -> Option<()> {
        while n > self.left {
            n -= self.left;
            let (&byte, tail) = self.input.split_first()?;
            self.byte = byte;
            self.input = tail;
            if self.byte == 0xff {
                self.input = self.input.strip_prefix(&[0])?;
            }
            self.left = 8;
        }
        self.left -= n;
        Some(())
    }

    fn symbol(&mut self, table: &[u8]) -> Option<u8> {
        let (counts, values) = table.split_at_checked(16)?;
        let mut code = 0;
        let mut first = 0;
        for &count in counts {
            self.skip(1)?;
            code = code * 2 + usize::from((self.byte >> self.left) & 1);
            let count = usize::from(count);
            if code < count {
                return values.get(first + code).copied();
            }
            code -= count;
            first += count;
        }
        None
    }

    fn scan(
        &mut self,
        frame: &[u8],
        params: &[u8],
        tables: &[&[u8]; 8],
        restart: u32,
    ) -> Option<()> {
        let [w, h] = size(frame)?;
        let channels = frame[6..].chunks_exact(3);
        let max_x = u32::from(channels.clone().map(|c| c[1] >> 4).max()?);
        let max_y = u32::from(channels.clone().map(|c| c[1] & 15).max()?);
        let (components, spectral) = params.split_at(params.len() - 3);
        let mut blocks = [(0, 0); 10];
        let mut count = 0;
        let (mut x, mut y) = (1, 1);
        for pair in components.chunks_exact(2) {
            let sample = channels.clone().find(|c| c[0] == pair[0])?[1];
            let (a, b) = (sample >> 4, sample & 15);
            if a == 0 || b == 0 || pair[1] & 0xcc != 0 {
                return None;
            }
            let repeats = if components.len() == 2 {
                (x, y) = (u32::from(a), u32::from(b));
                1
            } else {
                a * b
            };
            for _ in 0..repeats {
                *blocks.get_mut(count)? =
                    (usize::from(pair[1] >> 4), 4 + usize::from(pair[1] & 15));
                count += 1;
            }
        }
        let units = (w * x).div_ceil(8 * max_x) * (h * y).div_ceil(8 * max_y);
        for unit in 0..units {
            if restart != 0 && unit != 0 && unit % restart == 0 {
                self.left = 0;
                self.input = self
                    .input
                    .strip_prefix(&[0xff, 0xd0 + ((unit / restart - 1) % 8) as u8])?;
            }
            for &(dc, ac) in &blocks[..count] {
                let bits = self.symbol(tables[dc])?;
                if bits > 15 {
                    return None;
                }
                self.skip(bits)?;
                if spectral[1] == 0 {
                    continue;
                }
                let mut k = 1;
                while k < 64 {
                    let code = self.symbol(tables[ac])?;
                    if code == 0 {
                        break;
                    }
                    k += 1 + (code >> 4);
                    if k > 64 || code & 15 == 0 && code != 0xf0 {
                        return None;
                    }
                    self.skip(code & 15)?;
                }
            }
        }
        Some(())
    }
}
