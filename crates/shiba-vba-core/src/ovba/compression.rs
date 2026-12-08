use crate::error::{Result, ShibaError};

/// MS-OVBA 2.4.1.3.1 decompression algorithm.
pub fn decompress(compressed: &[u8], offset: usize) -> Result<Vec<u8>> {
    if offset >= compressed.len() {
        return Ok(Vec::new());
    }
    if compressed[offset] != 0x01 {
        return Err(ShibaError::InvalidFormat(format!(
            "Invalid MS-OVBA compressed container signature: 0x{:02X}",
            compressed[offset]
        )));
    }

    let mut output = Vec::with_capacity((compressed.len() - offset).saturating_mul(2).max(256));
    let mut pos = offset + 1;

    while pos + 2 <= compressed.len() {
        let header = u16::from_le_bytes([compressed[pos], compressed[pos + 1]]);
        pos += 2;

        let chunk_data_size = ((header & 0x0FFF) as usize) + 1;
        let chunk_signature = (header >> 12) & 0x07;
        let is_compressed = (header & 0x8000) != 0;

        if chunk_signature != 3 {
            break;
        }

        let chunk_end = (pos + chunk_data_size).min(compressed.len());
        if !is_compressed {
            let raw_len = 4096.min(chunk_end - pos);
            output.extend_from_slice(&compressed[pos..pos + raw_len]);
            pos = chunk_end;
            continue;
        }

        let chunk_out_start = output.len();
        while pos < chunk_end {
            let flag_byte = compressed[pos];
            pos += 1;

            for bit in 0..8 {
                if pos >= chunk_end {
                    break;
                }
                if (flag_byte & (1 << bit)) == 0 {
                    output.push(compressed[pos]);
                    pos += 1;
                } else {
                    if pos + 1 >= chunk_end {
                        pos = chunk_end;
                        break;
                    }
                    let copy_token = u16::from_le_bytes([compressed[pos], compressed[pos + 1]]);
                    pos += 2;

                    let difference = output.len() - chunk_out_start;
                    let bit_count = compute_copy_token_bit_count(difference);
                    let length_mask = 0xFFFFu16 >> bit_count;
                    let offset_mask = !length_mask;
                    let copy_len = ((copy_token & length_mask) as usize) + 3;
                    let copy_offset = (((copy_token & offset_mask) >> (16 - bit_count)) as usize) + 1;

                    if copy_offset == 0 || copy_offset > output.len() {
                        return Err(ShibaError::InvalidFormat(
                            "MS-OVBA CopyToken offset out of bounds".into(),
                        ));
                    }

                    for _ in 0..copy_len {
                        let b = output[output.len() - copy_offset];
                        output.push(b);
                    }
                }
            }
        }
        pos = chunk_end;
    }

    Ok(output)
}

/// MS-OVBA 2.4.1.3.6 compression algorithm (falls back to RawChunk when incompressible, never overflows 12-bit chunk size).
pub fn compress(uncompressed: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(uncompressed.len() / 2 + 16);
    out.push(0x01); // SignatureByte
    if uncompressed.is_empty() {
        return out;
    }

    let mut src_pos = 0usize;
    while src_pos < uncompressed.len() {
        let max_chunk_input = 4096.min(uncompressed.len() - src_pos);
        let mut chunk_buf = Vec::with_capacity(max_chunk_input.min(4096) + 64);
        let mut rel_pos = 0usize;
        let mut overflowed = false;

        while rel_pos < max_chunk_input {
            if chunk_buf.len() + 17 > 4096 {
                overflowed = true;
                break;
            }

            let flag_index = chunk_buf.len();
            chunk_buf.push(0);
            let mut flag_byte = 0u8;

            for bit in 0..8 {
                if rel_pos >= max_chunk_input {
                    break;
                }
                let mut best_len = 0usize;
                let mut best_offset = 0usize;
                let mut bit_count = 4usize;

                if rel_pos > 0 {
                    bit_count = compute_copy_token_bit_count(rel_pos);
                    let max_len = ((0xFFFFusize >> bit_count) + 3).min(max_chunk_input - rel_pos);
                    let max_offset = rel_pos.min(1usize << bit_count);

                    if max_len >= 3 {
                        let cur = src_pos + rel_pos;
                        let b0 = uncompressed[cur];
                        let b1 = uncompressed[cur + 1];
                        let b2 = uncompressed[cur + 2];

                        for off in 1..=max_offset {
                            let cand = cur - off;
                            if uncompressed[cand] != b0
                                || uncompressed[cand + 1] != b1
                                || uncompressed[cand + 2] != b2
                            {
                                continue;
                            }
                            let mut len = 3usize;
                            while len < max_len && uncompressed[cand + len] == uncompressed[cur + len]
                            {
                                len += 1;
                            }
                            if len > best_len {
                                best_len = len;
                                best_offset = off;
                                if best_len == max_len {
                                    break;
                                }
                            }
                        }
                    }
                }

                if best_len >= 3 {
                    flag_byte |= 1u8 << bit;
                    let copy_token: u16 =
                        (((best_offset - 1) as u16) << (16 - bit_count)) | ((best_len - 3) as u16);
                    chunk_buf.extend_from_slice(&copy_token.to_le_bytes());
                    rel_pos += best_len;
                } else {
                    chunk_buf.push(uncompressed[src_pos + rel_pos]);
                    rel_pos += 1;
                }
            }

            chunk_buf[flag_index] = flag_byte;
        }

        if overflowed && max_chunk_input == 4096 {
            let raw_header: u16 = 0x3FFF;
            out.extend_from_slice(&raw_header.to_le_bytes());
            out.extend_from_slice(&uncompressed[src_pos..src_pos + 4096]);
            src_pos += 4096;
        } else {
            let comp_header: u16 = 0xB000 | (((chunk_buf.len() - 1) as u16) & 0x0FFF);
            out.extend_from_slice(&comp_header.to_le_bytes());
            out.extend_from_slice(&chunk_buf);
            src_pos += rel_pos;
        }
    }

    out
}

fn compute_copy_token_bit_count(difference: usize) -> usize {
    let mut bit_count = 4usize;
    while bit_count < 12 && (1usize << bit_count) < difference {
        bit_count += 1;
    }
    bit_count
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn roundtrip_compression_ascii_and_gbk() {
        let sample = b"Attribute VB_Name = \"mod_Test\"\r\nOption Explicit\r\nPublic Sub Hello()\r\n    MsgBox \"Hello ShibaVBA Studio! Hello ShibaVBA Studio!\"\r\nEnd Sub\r\n";
        let comp = compress(sample);
        let decomp = decompress(&comp, 0).unwrap();
        assert_eq!(decomp, sample);
    }

    #[test]
    fn roundtrip_large_incompressible_block() {
        let mut data = Vec::with_capacity(9000);
        let mut x: u32 = 0x12345678;
        for _ in 0..9000 {
            x = x.wrapping_mul(1664525).wrapping_add(1013904223);
            data.push((x >> 24) as u8);
        }
        let comp = compress(&data);
        let decomp = decompress(&comp, 0).unwrap();
        assert_eq!(decomp, data);
    }
}
