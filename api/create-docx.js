import { Document, Packer, Paragraph, HeadingLevel, ImageRun } from "docx";
import axios from "axios";

export const config = { runtime: "edge" };

export default async function handler(req) {
  try {
    const { titulo, caracteristicas = [], imagenes = [] } = await req.json();

    const children = [];
    children.push(new Paragraph({ text: titulo || "Sense títol", heading: HeadingLevel.HEADING_1 }));
    children.push(new Paragraph({ text: "Característiques", heading: HeadingLevel.HEADING_2 }));

    caracteristicas.forEach((c) => {
      children.push(new Paragraph({ text: "• " + c }));
    });

    children.push(new Paragraph({ text: "Imatges", heading: HeadingLevel.HEADING_2 }));

    for (let i = 0; i < Math.min(3, imagenes.length); i++) {
      try {
        const res = await axios.get(imagenes[i], { responseType: "arraybuffer" });
        children.push(
          new Paragraph(
            new ImageRun({
              data: res.data,
              transformation: { width: 400, height: 250 },
            })
          )
        );
      } catch {
        children.push(new Paragraph({ text: "Imatge no disponible: " + imagenes[i] }));
      }
    }

    const doc = new Document({ sections: [{ children }] });
    const buffer = await Packer.toBuffer(doc);
    const b64 = Buffer.from(buffer).toString("base64");

    return new Response(
      JSON.stringify({
        fileName: "fitxa-cotxe.docx",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        data: b64,
      }),
      { headers: { "Content-Type": "application/json" } }
    );
  } catch (error) {
    return new Response(JSON.stringify({ error: error.message }), { status: 500 });
  }
}
