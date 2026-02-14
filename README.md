# 报销资料整理脚本（内容识别版）

`reimburse_organizer.py` 会递归扫描指定目录中的图片和 PDF，**通过文件内容（OCR/文本提取）**识别病历与发票，并按“就诊日期 + 就诊人”归档到 `报销` 目录，然后生成汇总 Excel。

## 用法

```bash
python3 reimburse_organizer.py [扫描目录] --output [输出目录]
```

## 输出结构

- `报销/YYYY-MM-DD_就诊人/病历/*`
- `报销/YYYY-MM-DD_就诊人/发票/*`
- `报销/待人工确认/*`（识别不出日期/姓名/类型的文件）
- `报销/报销汇总.xlsx`

## 识别逻辑

1. **仅处理图片/PDF**：`.pdf/.png/.jpg/.jpeg/.jfif/.bmp/.gif/.webp/.tif/.tiff/.heic/.heif/.heix`
2. **文本提取**：
   - PDF 优先尝试 `pypdf`，其次 `pdfplumber`
   - 图片尝试 `Pillow + pytesseract`
3. **分类规则**：
   - 病历关键词：`病历/门诊/住院/出院记录/诊断/患者`
   - 发票关键词：`发票/票据/收据/金额/价税/税额`
4. **信息抽取**：
   - 日期：`YYYY-MM-DD`、`YYYY/MM/DD`、`YYYY年M月D日`、`YYYYMMDD`
   - 就诊人：优先匹配 `姓名: 张三 / 患者: 张三 / 就诊人: 张三`，否则回退到疑似姓名片段

> 如果 OCR 依赖未安装，或者文件是纯扫描件但无法识别，文件会进入 `待人工确认`。


> 说明：iPhone 常见是 HEIC/HEIF（你提到的 heix 也已兼容）。若系统缺少 HEIC 解码支持，文件会进入 `待人工确认`。
