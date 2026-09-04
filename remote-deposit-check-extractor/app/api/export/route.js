const { buildWorkbook } = require("../../../lib/buildWorkbook");

export const runtime = "nodejs";

export async function POST(req) {
  let body;
  try {
    body = await req.json();
  } catch (err) {
    return Response.json({ error: "Invalid request body." }, { status: 400 });
  }

  const rows = Array.isArray(body.rows) ? body.rows : [];
  const files = Array.isArray(body.files) ? body.files : [];

  const workbook = await buildWorkbook({ rows, files });
  const buffer = await workbook.xlsx.writeBuffer();

  return new Response(buffer, {
    status: 200,
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="Remote_Deposit.xlsx"`,
    },
  });
}
