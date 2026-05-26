from bs4 import BeautifulSoup
from docx import Document

def html_table_to_word(html_content, output_file):
    soup = BeautifulSoup(html_content, "html.parser")

    doc = Document()

    tables = soup.find_all("table")

    for table in tables:
        rows = table.find_all("tr")

        # Get max column count
        max_cols = max(len(row.find_all(["td", "th"])) for row in rows)

        word_table = doc.add_table(rows=len(rows), cols=max_cols)

        # Add borders
        word_table.style = "Table Grid"

        for r, row in enumerate(rows):
            cells = row.find_all(["td", "th"])

            for c, cell in enumerate(cells):
                word_table.cell(r, c).text = cell.get_text(strip=True)

    doc.save(output_file)
    print(f"Saved: {output_file}")


# --- YOUR HTML ---

html_content = """
<div class="ql-table-wrapper" data-table-id="fqk1ur7cmq" contenteditable="false">
    <table class="ql-table" data-table-id="fqk1ur7cmq" cellspacing="0" cellpadding="0"
        style="margin-right: auto;">

        <colgroup data-full="true" data-table-id="fqk1ur7cmq">
            <col width="33.3333%" data-full="true"
                data-table-id="fqk1ur7cmq" data-col-id="f2qaw8fa">
            <col width="33.3333%" data-full="true"
                data-table-id="fqk1ur7cmq" data-col-id="dakm2jfq">
            <col width="33.3333%" data-full="true"
                data-table-id="fqk1ur7cmq" data-col-id="vfov7y98mn">
        </colgroup>

        <tbody data-table-id="fqk1ur7cmq">

            <tr class="ql-table-row"
                data-table-id="fqk1ur7cmq"
                data-row-id="bvdbszb011"
                data-wrap-tag="tbody">

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="bvdbszb011"
                    data-col-id="f2qaw8fa">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="bvdbszb011"
                        data-col-id="f2qaw8fa"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C1R1</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="bvdbszb011"
                    data-col-id="dakm2jfq">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="bvdbszb011"
                        data-col-id="dakm2jfq"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C2R1</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="bvdbszb011"
                    data-col-id="vfov7y98mn">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="bvdbszb011"
                        data-col-id="vfov7y98mn"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C3R1</p>

                    </div>
                </td>
            </tr>

            <tr class="ql-table-row"
                data-table-id="fqk1ur7cmq"
                data-row-id="33ldqz9d1z"
                data-wrap-tag="tbody">

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="33ldqz9d1z"
                    data-col-id="f2qaw8fa">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="33ldqz9d1z"
                        data-col-id="f2qaw8fa"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C1R2</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="33ldqz9d1z"
                    data-col-id="dakm2jfq">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="33ldqz9d1z"
                        data-col-id="dakm2jfq"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C2R2</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="33ldqz9d1z"
                    data-col-id="vfov7y98mn">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="33ldqz9d1z"
                        data-col-id="vfov7y98mn"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C3R2</p>

                    </div>
                </td>
            </tr>

            <tr class="ql-table-row"
                data-table-id="fqk1ur7cmq"
                data-row-id="5lxduj6g8m"
                data-wrap-tag="tbody">

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="5lxduj6g8m"
                    data-col-id="f2qaw8fa">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="5lxduj6g8m"
                        data-col-id="f2qaw8fa"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C1R3</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="5lxduj6g8m"
                    data-col-id="dakm2jfq">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="5lxduj6g8m"
                        data-col-id="dakm2jfq"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C2R3</p>

                    </div>
                </td>

                <td class="ql-table-cell"
                    data-table-id="fqk1ur7cmq"
                    data-row-id="5lxduj6g8m"
                    data-col-id="vfov7y98mn">

                    <div class="ql-table-cell-inner"
                        data-table-id="fqk1ur7cmq"
                        data-row-id="5lxduj6g8m"
                        data-col-id="vfov7y98mn"
                        data-rowspan="1"
                        data-colspan="1"
                        data-tag="td"
                        data-wrap-tag="tbody"
                        contenteditable="true">

                        <p>C3R3</p>

                    </div>
                </td>
            </tr>

        </tbody>
    </table>
</div>
"""

html_table_to_word(html_content, "output.docx")