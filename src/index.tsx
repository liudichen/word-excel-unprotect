import React, { type ChangeEvent, useCallback, useRef, useState } from "react";
import JSZip from "jszip";

import "./style.css";
export const getFileArrayBuffer = async (file: Blob) => {
  return await new Promise<ArrayBuffer | null>((resolve) => {
    const reader = new FileReader();
    reader.onload = function (e) {
      resolve(e.target?.result as ArrayBuffer);
    };
    reader.onerror = function () {
      resolve(null);
    };
    reader.readAsArrayBuffer(file);
  });
};

export interface GetFileMagicNumberOptions {
  /**
   * 读取的字节数
   * @default 4
   */
  bytes?: number;
  /**
   * 返回的格式
   * @default 'numberArray'
   */
  format?: "hex" | "numberArray";
  /**
   * 十六进制为小写?
   * @default false
   */
  upperCase?: boolean;
}

/**截取文件的前几个字节，解析以获取文件的魔数 */
export const getFileMagicNumber = async (file: File, options?: GetFileMagicNumberOptions) => {
  if (!file || !(file instanceof Blob)) {
    return null;
  }
  const { bytes = 4, format = "numberArray", upperCase = false } = options || {};
  const slice = file.slice(0, bytes);
  const buffer = await getFileArrayBuffer(slice);
  if (!buffer) return null;
  const unit8Array = new Uint8Array(buffer);
  const numbers: number[] = [];
  for (let i = 0; i < unit8Array.length; i++) {
    numbers.push(unit8Array[i]);
  }
  if (format === "numberArray") {
    return numbers;
  } else {
    let hex = numbers
      .map((x) => {
        const str = x.toString(16);
        return str.length === 1 ? "0" + str : str;
      })
      .join("");
    return upperCase ? hex.toUpperCase() : hex.toLowerCase();
  }
};

const xmlStringReplacer = (xml: string, tagName: string) => {
  if (typeof xml !== "string") return null;
  const start = xml.indexOf(`<${tagName}`);
  if (start !== -1) {
    const endTag1 = `</${tagName}>`;
    let end = xml.indexOf(endTag1);
    if (end !== -1) {
      return xml.slice(0, start) + xml.slice(end + endTag1.length);
    } else {
      const endTag2 = `/>`;
      end = xml.indexOf(endTag2, start);
      if (end !== -1) {
        return xml.slice(0, start) + xml.slice(end + endTag2.length);
      }
    }
  }
  return null;
};

interface WordOrExcelUnprotectProps {
  className?: string;
  /**
   * @default 'zh'
   */
  lang?: ("zh" | "en") & {};
  translations?: Record<keyof typeof wordOrExcelUnprotectTranslations, Record<string, string>>;
  /**
   * @default 'iimm-'
   */
  fileNamePrefix?: string;
}

export let validDocExts = ["docx", "docm", "dotm"];
export let validExcelExts = ["xlsx", "xlsm"];

export let wordOrExcelUnprotectTranslations = {
  reset: {
    zh: "重置",
    en: "Reset",
  },
  unprotect: {
    zh: "解除限制",
    en: "Unprotect",
  },
  extentionCheckMsg: {
    zh: `不是支持的docx或xlsx文件格式,请另存为(直接修改扩展名无效)支持的格式：`,
    en: `Not a supported docx or xlsx file format, please save as (modifying the extension name directly is invalid) supported formats: `,
  },
  magicNumberCheckMsg: {
    zh: "文件魔数检查：不是有效的docx或xlsx文件",
    en: "File magic number check: not a valid docx or xlsx file",
  },
  xmlCheckMsg: {
    zh: "文件结构检查：不是有效的docx或xlsx文件",
    en: "File structure check: not a valid docx or xlsx file",
  },
  unknownErrorMsg: {
    zh: "未知错误",
    en: "Unknown error",
  },
  noEdittingRestrictionMsg: {
    zh: "原文件没有限制编辑",
    en: "The original file does not have any editing restrictions",
  },
};

export const WordOrExcelUnprotect = ({
  className,
  lang = "zh",
  translations,
  fileNamePrefix,
}: WordOrExcelUnprotectProps) => {
  const [file, setFile] = useState<File>();
  const fileRef = useRef<File>(file);
  const [loading, setLoading] = useState(false);
  const [err, setErr] = useState<string>("");
  const inputRef = useRef<HTMLInputElement>(null);
  const onChange = useCallback(
    (e: ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0] || undefined;
      setFile(file);
      fileRef.current = file;
      setErr("");
    },
    [setFile, setErr]
  );
  const onReset = useCallback(() => {
    setFile(undefined);
    fileRef.current = undefined;
    setErr("");
    if (inputRef.current) {
      inputRef.current.value = "";
    }
  }, [setFile, setErr]);

  const onRemoveProtect = useCallback(async () => {
    if (!fileRef.current) return;
    const ext = fileRef.current.name.slice(fileRef.current.name.lastIndexOf(".") + 1).toLowerCase();
    if (!validDocExts.includes(ext) && !validExcelExts.includes(ext)) {
      setErr(
        `${
          translations?.extentionCheckMsg?.[lang || "en"] ??
          wordOrExcelUnprotectTranslations.extentionCheckMsg[lang || "en"]
        }${validDocExts.join("、")}、${validExcelExts.join("、")}`
      );
      return;
    }
    let type: "docx" | "xlsx" = validDocExts.includes(ext) ? "docx" : "xlsx";
    setLoading(true);
    let isValid = true;
    try {
      const numbers = await getFileMagicNumber(fileRef.current, { format: "hex" });
      if (numbers !== "504b0304") {
        isValid = false;
      }
    } catch (error) {
      isValid = false;
    }
    if (!isValid) {
      setLoading(false);
      setErr(
        translations?.magicNumberCheckMsg?.[lang || "en"] ??
          wordOrExcelUnprotectTranslations.magicNumberCheckMsg[lang || "en"]
      );
      return;
    }
    const buffer = await getFileArrayBuffer(fileRef.current);
    let zip: JSZip | null = null;
    try {
      let change = false;
      zip = await JSZip.loadAsync(buffer!);
      if (type === "docx" ? !zip.file("word/settings.xml") : !zip.file("xl/workbook.xml")) {
        throw new Error(
          translations?.xmlCheckMsg?.[lang || "en"] ?? wordOrExcelUnprotectTranslations.xmlCheckMsg[lang || "en"]
        );
      }
      if (type === "docx") {
        let settings: string | null = await zip.file("word/settings.xml")!.async("text");
        let xml = xmlStringReplacer(settings, "w:documentProtection");
        if (xml) {
          zip.file("word/settings.xml", xml);
          xml = null;
          change = true;
        }
        settings = null;
      } else {
        let workbook: string | null = await zip.file("xl/workbook.xml")!.async("text");
        let xml = xmlStringReplacer(workbook, "workbookProtection");
        if (xml) {
          zip.file("xl/workbook.xml", xml);
          xml = null;
          change = true;
        }
        workbook = null;
        const sheets = Object.keys(zip.files).filter((x) => x.startsWith("xl/worksheets/") && x.endsWith(".xml"));
        for (const sheet of sheets) {
          let sheetXml: string | null = await zip.file(sheet)!.async("text");
          let xml = xmlStringReplacer(sheetXml, "sheetProtection");
          if (xml) {
            zip.file(sheet, xml);
            xml = null;
            change = true;
          }
          sheetXml = null;
        }
      }
      if (!change) {
        throw new Error(
          translations?.noEdittingRestrictionMsg?.[lang || "en"] ??
            wordOrExcelUnprotectTranslations.noEdittingRestrictionMsg[lang || "en"]
        );
      }
      let url = URL.createObjectURL(await zip.generateAsync({ type: "blob" }));
      let a = document.createElement("a");
      a.download = `${fileNamePrefix ?? ""}${fileRef.current.name}`;
      a.href = url;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    } catch (error) {
      setErr(
        (error as any)?.message ||
          (translations?.unknownErrorMsg?.[lang || "en"] ??
            wordOrExcelUnprotectTranslations.unknownErrorMsg[lang || "en"])
      );
      zip = null;
    }
    setLoading(false);
  }, [setErr, setLoading]);

  return (
    <div className={`iimm-unprotect-container ${className || ""}`}>
      <input className="iimm-unprotect-input" type="file" accept=".xlsx,.docx" ref={inputRef} onChange={onChange} />
      {Boolean(err) && <div className="iimm-unprotect-error">{err}</div>}
      {Boolean(file) && (
        <div className="iimm-unprotect-buttons">
          <button onClick={onReset} className="iimm-unprotect-reset">
            {translations?.reset?.[lang || "en"] ?? wordOrExcelUnprotectTranslations.reset[lang || "en"]}
          </button>
          <button onClick={onRemoveProtect} disabled={loading} className="iimm-unprotect-action">
            {translations?.unprotect?.[lang || "en"] ?? wordOrExcelUnprotectTranslations.unprotect[lang || "en"]}
          </button>
        </div>
      )}
    </div>
  );
};
