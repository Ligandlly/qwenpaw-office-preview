import React from "react";
import { render, screen } from "@testing-library/react";
import { describe, expect, it } from "vitest";

import { OfficeViewer } from "../src/OfficeViewer";
import type { PreviewState } from "../src/usePreview";

const blob = new Blob(["file-bytes"]);

describe("OfficeViewer download button", () => {
  it("shows the download button while the file is still loading", () => {
    const state: PreviewState = {
      status: "loading",
      filename: "big.xlsx",
      blob,
    };
    render(<OfficeViewer state={state} />);
    expect(screen.getByLabelText("下载原文件")).toBeTruthy();
    // Rendering has not finished, so no open-in-window button yet.
    expect(screen.queryByLabelText("新窗口打开")).toBeNull();
  });

  it("keeps the download button when conversion failed but the blob is known", () => {
    const state: PreviewState = {
      status: "error",
      filename: "big.xlsx",
      error: "boom",
      blob,
    };
    render(<OfficeViewer state={state} />);
    expect(screen.getByLabelText("下载原文件")).toBeTruthy();
  });

  it("hides the download button before any source blob is resolved", () => {
    const state: PreviewState = { status: "loading", filename: "big.xlsx" };
    render(<OfficeViewer state={state} />);
    expect(screen.queryByLabelText("下载原文件")).toBeNull();
  });
});
