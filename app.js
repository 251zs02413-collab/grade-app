const express = require('express');
const XlsxPopulate = require('xlsx-populate');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.urlencoded({ extended: true }));

const students = [];

function escapeHtml(value) {
    return String(value).replace(/[&<>"']/g, c => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#39;'
    }[c]));
}

app.get('/', (req, res) => {
    const rows = students.map(s => `
        <tr>
            <td>${escapeHtml(s.name)}</td>
            <td>${s.english}</td>
            <td>${s.japanese}</td>
            <td>${s.math}</td>
            <td>${s.average.toFixed(1)}</td>
        </tr>
    `).join('');

    res.send(`
    <!DOCTYPE html>
    <html lang="ja">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>かんたん成績管理</title>
        <style>
            * { box-sizing: border-box; }
            body {
                font-family: sans-serif;
                background: #eef3f8;
                color: #334155;
                margin: 0;
                padding: 20px;
            }
            main {
                max-width: 750px;
                margin: 30px auto;
                background: white;
                padding: 25px;
                border-radius: 15px;
                box-shadow: 0 4px 15px #0001;
            }
            h1 {
                color: #2563eb;
                text-align: center;
            }
            input {
                width: 100%;
                padding: 12px;
                margin: 8px 0 15px;
                border: 1px solid #ccc;
                border-radius: 6px;
            }
            button, .download {
                display: block;
                width: 100%;
                padding: 14px;
                background: #2563eb;
                color: white;
                border: none;
                border-radius: 8px;
                text-align: center;
                text-decoration: none;
                cursor: pointer;
                font-size: 16px;
            }
            .download {
                background: #16804a;
                margin-top: 20px;
            }
            table {
                width: 100%;
                border-collapse: collapse;
                margin-top: 20px;
            }
            th, td {
                padding: 10px 5px;
                border: 1px solid #ddd;
                text-align: center;
            }
            th {
                background: #2563eb;
                color: white;
            }
            .note {
                font-size: 12px;
                color: #64748b;
            }
        </style>
    </head>
    <body>
        <main>
            <h1>かんたん成績管理</h1>
            <p>教科ごとの点数を登録して、成績を管理しよう！</p>
            <form action="/add" method="POST">
                <label>生徒の名前</label>
                <input name="name" maxlength="50" required>
                <label>英語</label>
                <input type="number" name="english"
                    min="0" max="100" required>
                <label>国語</label>
                <input type="number" name="japanese"
                    min="0" max="100" required>
                <label>数学</label>
                <input type="number" name="math"
                    min="0" max="100" required>
                <button type="submit">成績を登録する</button>
            </form>

            <h2>成績一覧</h2>
            <table>
                <tr>
                    <th>名前</th>
                    <th>英語</th>
                    <th>国語</th>
                    <th>数学</th>
                    <th>平均</th>
                </tr>
                ${rows}
            </table>

            <a class="download" href="/download">
                Excelファイルをダウンロード
            </a>
            <p class="note">
                学習用アプリです。架空の名前を使用してください。
                登録内容は利用者間で共有され、
                サーバー再起動時に消去されます。
            </p>
        </main>
    </body>
    </html>
    `);
});

app.post('/add', (req, res) => {
    const name = String(req.body.name || '').trim();
    const scores = ['english', 'japanese', 'math']
        .map(key => Number(req.body[key]));

    if (!name || name.length > 50 ||
        scores.some(n => !Number.isInteger(n) || n < 0 || n > 100) ||
        ['english', 'japanese', 'math'].some(
            key => !String(req.body[key] ?? '').trim()
        )) {
        return res.status(400).send('入力内容を確認してください。');
    }

    const [english, japanese, math] = scores;
    const average = (english + japanese + math) / 3;

    students.push({ name, english, japanese, math, average });

    res.redirect('/');
});

app.get('/download', async (req, res) => {
    try {
        const workbook = await XlsxPopulate.fromBlankAsync();
        const sheet = workbook.sheet(0);

        sheet.cell('A1').value([
            ['名前', '英語', '国語', '数学', '平均'],
            ...students.map(s => [
                s.name, s.english, s.japanese, s.math, s.average
            ])
        ]);

        sheet.range('A1:E1').style({
            bold: true,
            fill: '2563EB',
            fontColor: 'FFFFFF'
        });

        sheet.column('A').width(20);
        sheet.column('E').style('numberFormat', '0.0');

        const data = await workbook.outputAsync();

        res.setHeader('Content-Disposition',
            'attachment; filename="grades.xlsx"');
        res.setHeader('Content-Type',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');

        res.send(data);
    } catch (error) {
        console.error(error);
        res.status(500).send('Excelの作成に失敗しました。');
    }
});

app.listen(PORT, '0.0.0.0', () => {
    console.log('Server started on port ' + PORT);
});
