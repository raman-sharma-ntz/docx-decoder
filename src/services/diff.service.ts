import { Request, Response } from "express";
import { DocxService } from "./docx.service";
import path from "path";

export class DiffService {
  static async diffPreview(req: Request, res: Response) {
    try {
      const { id } = req.params;
      const { oldHtml, newHtml } = req.body;

      console.log("Diff request received:", {
        id,
        oldHtmlLength: oldHtml?.length,
        newHtmlLength: newHtml?.length,
      });

      if (!oldHtml || !newHtml) {
        return res.status(400).json({
          error: "Both oldHtml and newHtml are required",
          details: "Missing required parameters for diff comparison",
        });
      }

      if (typeof oldHtml !== "string" || typeof newHtml !== "string") {
        return res.status(400).json({
          error: "Invalid HTML content",
          details: "oldHtml and newHtml must be strings",
        });
      }

      // Generate the diff
      const diffHtml = await DocxService.generateHtmlDiff(oldHtml, newHtml);

      console.log("Diff generated successfully:", {
        diffLength: diffHtml.length,
        hasDiffAdded: diffHtml.includes("diff-added"),
        hasDiffRemoved: diffHtml.includes("diff-removed"),
      });

      res.json({
        success: true,
        diff: diffHtml,
        stats: {
          oldLength: oldHtml.length,
          newLength: newHtml.length,
          diffLength: diffHtml.length,
        },
      });
    } catch (error: any) {
      console.error("Diff preview error:", error);
      res.status(500).json({
        error: "Diff preview failed",
        details: error.message,
        stack: process.env.NODE_ENV === "development" ? error.stack : undefined,
      });
    }
  }
}
