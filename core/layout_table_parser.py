"""
Universal Layout Table Engine.
High-precision table and structured data reconstruction for any PDF document:
Mutual Fund Capital Gain statements, Demat/Portfolio holdings, Invoices,
Salary Slips, GST Returns, and borderless/partially bordered tables.
"""

import re


class UniversalLayoutTableEngine:
    def __init__(self):
        pass

    def extract_tables_from_pdf(self, pdf):
        """
        Extracts structured tables and metadata across all pages of any PDF document.

        Args:
            pdf: pdfplumber PDF instance.

        Returns:
            dict: {
                'tables': list of table dicts,
                'metadata': list of [key, value],
                'notes': list of str,
                'has_data': bool
            }
        """
        all_tables = []
        global_metadata = []
        global_notes = []

        for p_idx, page in enumerate(pdf.pages):
            page_num = p_idx + 1
            words = page.extract_words(x_tolerance=1)
            if not words:
                continue

            # Group words into visual lines
            visual_lines = {}
            for w in words:
                matched_top = None
                for top_k in visual_lines.keys():
                    if abs(w['top'] - top_k) <= 3.5:
                        matched_top = top_k
                        break
                if matched_top is not None:
                    visual_lines[matched_top].append(w)
                else:
                    visual_lines[w['top']] = [w]

            sorted_tops = sorted(visual_lines.keys())

            # Find vertical divider lines from page graphics
            v_lines = []
            for l in page.lines:
                if abs(l['x0'] - l['x1']) < 2 and l['height'] > 8:
                    v_lines.append(l['x0'])
            v_lines = sorted(set(round(x, 1) for x in v_lines))

            # Find horizontal rule lines
            h_lines = [l['top'] for l in page.lines if abs(l['top'] - l['bottom']) < 2 and l['width'] > 0.25 * page.width]
            h_lines = sorted(set(round(y, 1) for y in h_lines))

            # Step 1: Find candidate header lines
            candidate_header_lines = []
            for t in sorted_tops:
                ws = visual_lines[t]
                if len(ws) >= 4 and t > 40:
                    txt = " ".join(w['text'].lower() for w in ws)
                    col_markers = [
                        'description', 'date', 'units', 'amount', 'price', 'stt',
                        'cost', 'nav', 'value', 'tax', 'rate', 'total', 'indexation',
                        'purchase', 'redeemed', 'particulars', 'hsn', 'qty', 'balance',
                        'debit', 'credit', 'item', 'folio', 'symbol', 'isin'
                    ]
                    score = sum(1 for m in col_markers if m in txt)
                    if score >= 2:
                        candidate_header_lines.append((score, len(ws), t))

            if not candidate_header_lines:
                # Check for general text / notes on this page
                for t in sorted_tops:
                    line_txt = " ".join(w['text'] for w in sorted(visual_lines[t], key=lambda x: x['x0']))
                    if any(k in line_txt.lower() for k in ['disclaimer', 'note', 'terms and conditions', 'important information']):
                        global_notes.append(line_txt)
                continue

            candidate_header_lines.sort(key=lambda x: (x[0], x[1]), reverse=True)
            best_hdr_t = candidate_header_lines[0][2]

            # Collect sub-header words within adjacent lines
            sub_hdr_words = [w for w in words if best_hdr_t - 15 <= w['top'] <= best_hdr_t + 15]

            # Look for major section headers above best_hdr_t
            section_words = [w for w in words if best_hdr_t - 45 <= w['top'] < best_hdr_t - 15]
            section_blocks = []
            if section_words:
                sorted_sec = sorted(section_words, key=lambda w: w['x0'])
                curr_sec = []
                for sw in sorted_sec:
                    if not curr_sec:
                        curr_sec.append(sw)
                    else:
                        s_x1 = max(x['x1'] for x in curr_sec)
                        if sw['x0'] - s_x1 < 15 and not any(s_x1 < v < sw['x0'] for v in v_lines):
                            curr_sec.append(sw)
                        else:
                            s_txt = " ".join(x['text'] for x in curr_sec).strip()
                            s_x0 = min(x['x0'] for x in curr_sec)
                            section_blocks.append((s_x0, s_x1, s_txt))
                            curr_sec = [sw]
                if curr_sec:
                    s_txt = " ".join(x['text'] for x in curr_sec).strip()
                    section_blocks.append((min(x['x0'] for x in curr_sec), max(x['x1'] for x in curr_sec), s_txt))

            # Cluster sub-header words into columns
            sorted_hw = sorted(sub_hdr_words, key=lambda w: w['x0'])
            clusters = []
            for w in sorted_hw:
                if not clusters:
                    clusters.append([w])
                else:
                    c_x0 = min(x['x0'] for x in clusters[-1])
                    c_x1 = max(x['x1'] for x in clusters[-1])
                    has_v_line = any(c_x1 < v < w['x0'] + 1.0 for v in v_lines)
                    if not has_v_line and w['x0'] <= c_x1 + 6.0:
                        clusters[-1].append(w)
                    else:
                        clusters.append([w])

            if len(clusters) < 2:
                continue

            # Compute cutoffs between columns
            cutoffs = []
            for i in range(len(clusters) - 1):
                c1_x1 = max(x['x1'] for x in clusters[i])
                c2_x0 = min(x['x0'] for x in clusters[i + 1])
                lines_between = [v for v in v_lines if c1_x1 <= v <= c2_x0]
                if lines_between:
                    cutoffs.append(lines_between[0])
                else:
                    cutoffs.append((c1_x1 + c2_x0) / 2.0)

            # Build full column names (attach section prefix if available)
            col_names = []
            for c in clusters:
                c_sorted = sorted(c, key=lambda x: (x['top'], x['x0']))
                c_txt = " ".join(x['text'] for x in c_sorted)
                c_mid = (min(x['x0'] for x in c) + max(x['x1'] for x in c)) / 2.0

                sec_prefix = ""
                for s_x0, s_x1, s_txt in section_blocks:
                    if s_x0 - 5 <= c_mid <= s_x1 + 5:
                        m = re.search(r'([A-E]\s*:\s*[A-Za-z]+)', s_txt)
                        if m:
                            sec_prefix = f"[{m.group(1).replace(' ', '')}] "
                        elif "Grandfathered" in s_txt:
                            sec_prefix = "[Grandfathered] "
                        break

                col_names.append(f"{sec_prefix}{c_txt}")

            # Extract table rows and metadata
            table_top = best_hdr_t + 18.0
            table_bottom = page.height - 25.0

            h_below = [h for h in h_lines if h > best_hdr_t + 25]
            if h_below:
                table_bottom = max(h_below) + 15.0

            table_rows = []
            scheme_subheaders = []
            in_disclaimer = False

            for t in sorted_tops:
                line_ws = visual_lines[t]
                line_txt = " ".join(w['text'] for w in sorted(line_ws, key=lambda x: x['x0']))
                lower = line_txt.lower()

                if in_disclaimer:
                    if len(line_txt.strip()) > 5:
                        global_notes.append(line_txt)
                    continue

                if t < best_hdr_t - 45:
                    if any(k in line_txt for k in [':', 'Folio', 'PAN', 'Name', 'Status', 'Period', 'Date', 'GSTIN', 'Invoice']):
                        global_metadata.append(line_txt)
                elif table_top <= t <= table_bottom:
                    # Check if this line starts disclaimer / notes text
                    if lower.startswith(('*', 'disclaimer', 'note', 'for internal use', 'itn ')) or 'subscriptions is followed' in lower or 'terms and conditions' in lower:
                        in_disclaimer = True
                        global_notes.append(line_txt)
                        continue

                    # Check if this is a full-width section/scheme banner row
                    if any(k in line_txt for k in ['Fund', 'Scheme', 'ISIN', 'Category']) and not any(re.search(r'\b\d{1,3}(?:,\d{3})+\b', w['text']) for w in line_ws):
                        scheme_subheaders.append(line_txt)
                        full_row = [line_txt] + [""] * (len(col_names) - 1)
                        table_rows.append(full_row)
                    else:
                        row = self._place_words(line_ws, cutoffs, len(col_names))
                        # Only keep rows that have at least one valid cell
                        if any(c != "" for c in row):
                            table_rows.append(row)
                elif t > table_bottom:
                    if lower.startswith(('*', 'disclaimer', 'note', 'for internal use', 'itn ')):
                        in_disclaimer = True
                    if len(line_txt.strip()) > 5:
                        global_notes.append(line_txt)

            # Filter out pages that only have repeated headers and no real transaction data
            # A real data row contains numbers/amounts or dates
            has_financial_data = False
            for r in table_rows:
                row_str = " ".join(str(c) for c in r)
                if re.search(r'\b\d+\.\d{2,4}\b|\b\d{1,3}(?:,\d{3})+\b', row_str):
                    has_financial_data = True
                    break

            if has_financial_data and len(table_rows) >= 1:
                all_tables.append({
                    'page': page_num,
                    'title': scheme_subheaders[0] if scheme_subheaders else f"Page {page_num} Table",
                    'headers': col_names,
                    'rows': table_rows,
                    'col_count': len(col_names)
                })

        return {
            'tables': all_tables,
            'metadata': global_metadata,
            'notes': global_notes,
            'has_data': len(all_tables) > 0
        }

    def _place_words(self, words_list, cutoffs, col_count):
        row = [""] * col_count
        for w in sorted(words_list, key=lambda x: x['x0']):
            mid = (w['x0'] + w['x1']) / 2.0
            col_idx = len(cutoffs)
            for i, cut in enumerate(cutoffs):
                if mid < cut:
                    col_idx = i
                    break
            if row[col_idx]:
                row[col_idx] += " " + w['text']
            else:
                row[col_idx] = w['text']
        return row
