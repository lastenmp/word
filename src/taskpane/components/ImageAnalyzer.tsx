import * as React from "react";
import { useState, useRef } from "react";
import { Button, Field, tokens, makeStyles, Spinner, MessageBar, MessageBarBody } from "@fluentui/react-components";
import { ImageAdd24Regular, Dismiss24Regular } from "@fluentui/react-icons";
import { analyzeAndInsertImage } from "../taskpane";

type StatusType = { type: "loading" | "success" | "error"; msg: string } | null;

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    paddingLeft: "20px",
    paddingRight: "20px",
    paddingTop: "20px",
    paddingBottom: "20px",
    width: "100%",
  },
  sectionLabel: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
    marginBottom: "12px",
    alignSelf: "flex-start",
  },
  dropZone: {
    width: "100%",
    border: `2px dashed ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: "24px 16px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    cursor: "pointer",
    backgroundColor: tokens.colorNeutralBackground2,
    gap: "8px",
  },
  dropZoneActive: {
    borderColor: tokens.colorBrandStroke1,
    backgroundColor: tokens.colorBrandBackground2,
  },
  dropZoneIcon: {
    color: tokens.colorBrandForeground1,
    fontSize: "28px",
  },
  dropZoneLabel: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  dropZoneSub: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
  },
  previewWrap: {
    width: "100%",
    marginTop: "12px",
    borderRadius: tokens.borderRadiusMedium,
    overflow: "hidden",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  previewImg: {
    width: "100%",
    maxHeight: "150px",
    objectFit: "cover",
    display: "block",
  },
  previewFooter: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "6px 10px",
    borderTop: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  previewName: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    maxWidth: "80%",
  },
  analyzeBtn: {
    marginTop: "12px",
    width: "100%",
  },
  statusWrap: {
    marginTop: "12px",
    width: "100%",
  },
} as any);

const ImageAnalyzer: React.FC = () => {
  const styles = useStyles();
  const inputRef = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [previewUrl, setPreviewUrl] = useState<string>("");
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [status, setStatus] = useState<StatusType>(null);
  const [loading, setLoading] = useState<boolean>(false);

  const loadFile = (f: File) => {
    if (!f.type.startsWith("image/")) return;
    setFile(f);
    setPreviewUrl(URL.createObjectURL(f));
    setStatus(null);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    if (f) loadFile(f);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const f = e.dataTransfer.files?.[0];
    if (f) loadFile(f);
  };

  const handleClear = () => {
    setFile(null);
    setPreviewUrl("");
    setStatus(null);
    if (inputRef.current) inputRef.current.value = "";
  };

  const handleAnalyze = async () => {
    if (!file) return;
    setLoading(true);
    setStatus({ type: "loading", msg: "Starting…" });
    try {
      await analyzeAndInsertImage(file, (msg: string) => setStatus({ type: "loading", msg }));
      setStatus({ type: "success", msg: "Inserted into document at cursor." });
    } catch (err: any) {
      setStatus({ type: "error", msg: err.message || "Something went wrong." });
    } finally {
      setLoading(false);
    }
  };

  const dropZoneClass = `${styles.dropZone} ${isDragging ? styles.dropZoneActive : ""}`;

  return (
    <div className={styles.root}>
      <Field className={styles.sectionLabel} label="Analyze an image.." />

      <div
        className={dropZoneClass}
        onClick={() => inputRef.current?.click()}
        onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
      >
        <input
          ref={inputRef}
          type="file"
          accept="image/*"
          style={{ display: "none" }}
          onChange={handleFileChange}
        />
        <ImageAdd24Regular className={styles.dropZoneIcon} />
        <span className={styles.dropZoneLabel}>Click or drag an image here</span>
        <span className={styles.dropZoneSub}>JPEG, PNG, WEBP supported</span>
      </div>

      {file && previewUrl && (
        <div className={styles.previewWrap}>
          <img className={styles.previewImg} src={previewUrl} alt="Preview" />
          <div className={styles.previewFooter}>
            <span className={styles.previewName}>{file.name}</span>
            <Button
              appearance="subtle"
              size="small"
              icon={<Dismiss24Regular />}
              onClick={handleClear}
            />
          </div>
        </div>
      )}

      <Button
        className={styles.analyzeBtn}
        appearance="primary"
        size="large"
        disabled={!file || loading}
        onClick={handleAnalyze}
        icon={loading ? <Spinner size="medium" /> : undefined}
      >
        {loading ? "Analyzing…" : "Get Text"}
      </Button>

      {status && !loading && (
        <div className={styles.statusWrap}>
          <MessageBar intent={status.type === "success" ? "success" : "error"}>
            <MessageBarBody>{status.msg}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
};

export default ImageAnalyzer;
