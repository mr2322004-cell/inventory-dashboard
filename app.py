<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>تقرير الكمية الدفترية والفروقات - المخزن والمحل</title>
  <style>
    body {
      font-family: Tahoma, Arial, sans-serif;
      background: #0b1120;
      color: #e5e7eb;
      margin: 0;
      padding: 24px;
    }
    .container { max-width: 1100px; margin: auto; }
    h1 { color: #38bdf8; margin-bottom: 6px; }
    .sub { color: #94a3b8; margin-bottom: 24px; }
    .cards {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 14px;
      margin-bottom: 24px;
    }
    .card {
      background: #151f32;
      border: 1px solid #29364b;
      border-radius: 12px;
      padding: 16px;
    }
    .card .label { color: #94a3b8; font-size: 13px; }
    .card .val { font-size: 24px; font-weight: bold; margin-top: 6px; color: #f8fafc; }
    h2 { margin-top: 28px; color: #f8fafc; font-size: 18px; }
    table {
      width: 100%;
      border-collapse: collapse;
      background: #151f32;
      border-radius: 12px;
      overflow: hidden;
      margin-top: 10px;
    }
    th, td {
      padding: 10px 12px;
      border-bottom: 1px solid #29364b;
      text-align: right;
      font-size: 14px;
    }
    th { background: #1e293b; color: #38bdf8; }
    .loss { color: #f87171; font-weight: bold; }
    .gain { color: #4ade80; font-weight: bold; }
  </style>
</head>
<body>
  <div class="container">
    <h1>ملخص الكمية الدفترية والفروقات</h1>
    <div class="sub">المرجع: عمود <strong>كمية الوحدة الافتراضية</strong> مقابل <strong>الكمية المجرودة</strong></div>

    <div class="cards">
      <div class="card">
        <div class="label">إجمالي الدفتري (المخزن)</div>
        <div class="val">10,798</div>
      </div>
      <div class="card">
        <div class="label">إجمالي الفعلي (المخزن)</div>
        <div class="val">11,289.75</div>
      </div>
      <div class="card">
        <div class="label">إجمالي الدفتري (المحل)</div>
        <div class="val">30,364.14</div>
      </div>
      <div class="card">
        <div class="label">إجمالي الفعلي (المحل)</div>
        <div class="val">30,673.52</div>
      </div>
    </div>

    <h2>المخزن</h2>
    <table>
      <thead>
        <tr>
          <th>الملف</th>
          <th>السطور</th>
          <th>الكمية الدفترية</th>
          <th>الكمية الفعلية</th>
          <th>الفقد (العجز)</th>
          <th>الزيادة</th>
          <th>مظبوط</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>جرد الربع الاول رفيق مخزن.xlsx</td>
          <td>197</td>
          <td>2,255</td>
          <td>2,263.75</td>
          <td class="loss">88</td>
          <td class="gain">96.75</td>
          <td>165</td>
        </tr>
        <tr>
          <td>جرد الربع الثاني بشار مخزن.xlsx</td>
          <td>248</td>
          <td>8,543</td>
          <td>8,489</td>
          <td class="loss">672</td>
          <td class="gain">618</td>
          <td>194</td>
        </tr>
        <tr>
          <td>مواد لم تجرد بالمخزن.xlsx</td>
          <td>32</td>
          <td>0</td>
          <td>537</td>
          <td class="loss">18</td>
          <td class="gain">555</td>
          <td>0</td>
        </tr>
      </tbody>
    </table>

    <h2>المحل</h2>
    <table>
      <thead>
        <tr>
          <th>الملف</th>
          <th>السطور</th>
          <th>الكمية الدفترية</th>
          <th>الكمية الفعلية</th>
          <th>الفقد (العجز)</th>
          <th>الزيادة</th>
          <th>مظبوط</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>جرد المحل بشار.xlsx</td>
          <td>278</td>
          <td>3,467</td>
          <td>3,430</td>
          <td class="loss">244</td>
          <td class="gain">207</td>
          <td>145</td>
        </tr>
        <tr>
          <td>جرد ابوعبده المحل.xlsx</td>
          <td>1,091</td>
          <td>23,204.25</td>
          <td>20,556.95</td>
          <td class="loss">4,177.47</td>
          <td class="gain">1,530.16</td>
          <td>534</td>
        </tr>
        <tr>
          <td>جرد المحل رفيق.xlsx</td>
          <td>619</td>
          <td>3,692.89</td>
          <td>3,955.94</td>
          <td class="loss">309.50</td>
          <td class="gain">572.55</td>
          <td>403</td>
        </tr>
        <tr>
          <td>المواد التي لم تجرد بالمحل.xlsx</td>
          <td>480</td>
          <td>0</td>
          <td>2,730.63</td>
          <td class="loss">585.48</td>
          <td class="gain">3,316.12</td>
          <td>0</td>
        </tr>
      </tbody>
    </table>
  </div>
</body>
</html>
