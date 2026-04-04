"use client";

import { useState } from "react";
import {
  Card,
  CardContent,
  CardDescription,
  CardHeader,
  CardTitle,
} from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import { RadioGroup, RadioGroupItem } from "@/components/ui/radio-group";
import { Separator } from "@/components/ui/separator";

type TargetRow = {
  id: string;
  acos: string;
};

export default function UploadPage() {
  const [file, setFile] = useState<File | null>(null);
  const [catchAllAcos, setCatchAllAcos] = useState("");
  const [targetType, setTargetType] = useState("portfolio");
  const [isProcessing, setIsProcessing] = useState(false);
  const [targets, setTargets] = useState<TargetRow[]>([
    { id: "", acos: "" },
  ]);
  const [blacklist, setBlacklist] = useState("");

  const targetLabel =
    targetType === "portfolio" ? "Portfolio" : "SKU";

  const handleAddRow = () => {
    setTargets([...targets, { id: "", acos: "" }]);
  };

  const handleChangeTarget = (
    index: number,
    field: keyof TargetRow,
    value: string
  ) => {
    const updated = [...targets];
    updated[index][field] = value;
    setTargets(updated);
  };

  const handleUpload = async () => {
    if (!file || isProcessing) return;

    const targetsObj: Record<string, number> = {};
    targets.forEach((target) => {
      if (target.id && target.acos) {
        targetsObj[target.id] = Number(target.acos);
      }
    });

    const payload = {
      catchAllAcos: Number(catchAllAcos),
      targetType,
      targets: targetsObj,
      blacklist: blacklist.split(",").map((item) => item.trim()),
    };

    const formData = new FormData();
    formData.append("file", file);
    formData.append("config", JSON.stringify(payload));

    setIsProcessing(true);

    try {
      const res = await fetch("/api/process", {
        method: "POST",
        body: formData,
      });

      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = "processed.xlsx";
      anchor.click();
      window.URL.revokeObjectURL(url);
    } finally {
      setIsProcessing(false);
    }
  };

  return (
    <main className="min-h-screen bg-[linear-gradient(180deg,rgba(0,0,0,0.04),transparent_18rem)]">
      <div className="mx-auto flex w-full max-w-6xl flex-col gap-8 px-4 py-8 sm:px-6 sm:py-10 lg:grid lg:grid-cols-[minmax(0,0.9fr)_minmax(0,1.1fr)] lg:gap-12 lg:px-8 lg:py-16">
        <section className="flex flex-col justify-between gap-8 lg:sticky lg:top-0 lg:min-h-[calc(100vh-8rem)] lg:py-2">
          <div className="space-y-6">
            <div className="inline-flex w-fit border border-border px-3 py-1 text-[11px] uppercase tracking-[0.24em] text-muted-foreground">
              Excel Workflow
            </div>

            <div className="max-w-xl space-y-4">
              <h1 className="text-3xl leading-tight font-medium text-balance sm:text-4xl lg:text-5xl">
                Upload, tune, and export your cleaned campaign sheet.
              </h1>
              <p className="max-w-lg text-sm leading-6 text-muted-foreground sm:text-base">
                Set a catch-all ACoS, add target-specific overrides, blacklist
                the exceptions, and download the processed file in one pass.
              </p>
            </div>
          </div>

          <div className="grid gap-3 sm:grid-cols-3">
            <div className="border border-border bg-card/70 p-4 backdrop-blur-sm">
              <p className="text-[11px] uppercase tracking-[0.2em] text-muted-foreground">
                Step 1
              </p>
              <p className="mt-2 text-sm leading-5">
                Upload the workbook you want to process.
              </p>
            </div>
            <div className="border border-border bg-card/70 p-4 backdrop-blur-sm">
              <p className="text-[11px] uppercase tracking-[0.2em] text-muted-foreground">
                Step 2
              </p>
              <p className="mt-2 text-sm leading-5">
                Define global and per-target ACoS rules.
              </p>
            </div>
            <div className="border border-border bg-card/70 p-4 backdrop-blur-sm">
              <p className="text-[11px] uppercase tracking-[0.2em] text-muted-foreground">
                Step 3
              </p>
              <p className="mt-2 text-sm leading-5">
                Export the processed spreadsheet instantly.
              </p>
            </div>
          </div>
        </section>

        <section>
          <Card className="border border-border bg-card/90 py-0 shadow-[0_20px_70px_-40px_rgba(0,0,0,0.45)] backdrop-blur-sm">
            <CardHeader className="gap-2 border-b px-5 py-5 sm:px-6 sm:py-6">
              <CardTitle className="text-base sm:text-lg">
                Processing Setup
              </CardTitle>
              <CardDescription className="max-w-xl text-xs leading-5 sm:text-sm">
                Keep the form tight and predictable: enter your defaults, add
                any target-level overrides, then download the updated workbook.
              </CardDescription>
            </CardHeader>

            <CardContent className="space-y-8 px-5 py-5 sm:px-6 sm:py-6">
              <div className="grid gap-6 md:grid-cols-2">
                <div className="space-y-2">
                  <Label htmlFor="file-upload">Upload Excel File</Label>
                  <Input
                    id="file-upload"
                    type="file"
                    accept=".xlsx"
                    className="h-10"
                    disabled={isProcessing}
                    onChange={(e) => setFile(e.target.files?.[0] || null)}
                  />
                  <p className="text-xs leading-5 text-muted-foreground">
                    {isProcessing
                      ? "Processing workbook and preparing your download..."
                      : "Accepted format: `.xlsx`"}
                  </p>
                </div>

                <div className="space-y-2">
                  <Label htmlFor="catch-all-acos">Catch-all ACoS (%)</Label>
                  <Input
                    id="catch-all-acos"
                    placeholder="e.g. 25"
                    className="h-10"
                    disabled={isProcessing}
                    value={catchAllAcos}
                    onChange={(e) => setCatchAllAcos(e.target.value)}
                  />
                  <p className="text-xs leading-5 text-muted-foreground">
                    Applies when a target-specific override is not provided.
                  </p>
                </div>
              </div>

              <Separator />

              <div className="space-y-3">
                <div className="space-y-1">
                  <Label>Target Type</Label>
                  <p className="text-xs leading-5 text-muted-foreground">
                    Choose the identifier you want to manage throughout this
                    sheet.
                  </p>
                </div>

                <RadioGroup
                  defaultValue="portfolio"
                  disabled={isProcessing}
                  onValueChange={(value) => setTargetType(value)}
                  className="grid gap-3 sm:grid-cols-2"
                >
                  {["portfolio", "sku"].map((value) => {
                    const checked = targetType === value;
                    return (
                      <label
                        key={value}
                        htmlFor={value}
                        className="flex cursor-pointer items-start gap-3 border border-border p-4 transition-colors hover:bg-muted/50"
                      >
                        <RadioGroupItem value={value} id={value} />
                        <div className="space-y-1">
                          <span className="block text-xs uppercase tracking-[0.2em] text-muted-foreground">
                            {value}
                          </span>
                          <span className="block text-sm leading-5">
                            {value === "portfolio"
                              ? "Use portfolio IDs for targeting and blacklist rules."
                              : "Use SKU-based targeting and blacklist rules."}
                          </span>
                          {checked ? (
                            <span className="block text-xs text-muted-foreground">
                              Selected
                            </span>
                          ) : null}
                        </div>
                      </label>
                    );
                  })}
                </RadioGroup>
              </div>

              <Separator />

              <div className="space-y-4">
                <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
                  <div className="space-y-1">
                    <Label>{targetLabel} Targets</Label>
                    <p className="text-xs leading-5 text-muted-foreground">
                      Add explicit overrides for any {targetLabel.toLowerCase()}{" "}
                      that should use a different ACoS.
                    </p>
                  </div>

                  <Button
                    variant="outline"
                    onClick={handleAddRow}
                    className="h-10 px-4"
                  >
                    Add Target
                  </Button>
                </div>

                <div className="space-y-3">
                  {targets.map((target, index) => (
                    <div
                      key={index}
                      className="grid gap-3 border border-border/80 p-4 sm:grid-cols-[minmax(0,1fr)_10rem]"
                    >
                      <div className="space-y-2">
                        <Label htmlFor={`${targetType}-id-${index}`}>
                          {targetLabel} Identifier
                        </Label>
                        <Input
                          id={`${targetType}-id-${index}`}
                          placeholder={
                            targetType === "portfolio"
                              ? "Portfolio ID"
                              : "SKU"
                          }
                          className="h-10"
                          disabled={isProcessing}
                          value={target.id}
                          onChange={(e) =>
                            handleChangeTarget(index, "id", e.target.value)
                          }
                        />
                      </div>

                      <div className="space-y-2">
                        <Label htmlFor={`acos-${index}`}>ACoS %</Label>
                        <Input
                          id={`acos-${index}`}
                          placeholder="e.g. 18"
                          className="h-10"
                          disabled={isProcessing}
                          value={target.acos}
                          onChange={(e) =>
                            handleChangeTarget(index, "acos", e.target.value)
                          }
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <Separator />

              <div className="space-y-2">
                <Label htmlFor="blacklist">
                  Blacklist ({targetLabel} IDs)
                </Label>
                <Input
                  id="blacklist"
                  placeholder="comma separated values"
                  className="h-10"
                  disabled={isProcessing}
                  value={blacklist}
                  onChange={(e) => setBlacklist(e.target.value)}
                />
                <p className="text-xs leading-5 text-muted-foreground">
                  Separate multiple values with commas to exclude them from
                  processing.
                </p>
              </div>

              <Button
                onClick={handleUpload}
                disabled={!file || isProcessing}
                className="h-11 w-full text-sm"
              >
                {isProcessing ? (
                  <span className="inline-flex items-center gap-2">
                    <span className="h-4 w-4 animate-spin rounded-full border-2 border-current border-t-transparent" />
                    Processing...
                  </span>
                ) : (
                  "Process & Download"
                )}
              </Button>
            </CardContent>
          </Card>
        </section>
      </div>
    </main>
  );
}
