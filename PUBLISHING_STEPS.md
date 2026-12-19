# 仓库发布与 DOI 回填操作说明

本文件不属于投稿材料，仅供作者`完成 GitHub 推送与 Zenodo 归档。`

## `一、当前状态`

`Code/` 已是可发布的 git 仓库，包含 1 次提交（`v1.0.0`），全部路径已改为相对路径，  
输入数据通过环境变量指定，代码仓内不含个体级 TCGA/GEO 数据。

- 仓库内容：13 个文件（源码、README、DATA_SOURCES、requirements、CITATION、LICENSE）
- 被 `.gitignore` 拦截：`tcga_luad_scored.csv`、`quantiseq_fractions.csv` 等个体级表，及 `*.tif` 原始图
- 未完成：推送到 GitHub、Zenodo 归档、回填 DOI

## 二、推送到 GitHub

本机未安装 `gh`，也没有远程仓库凭据，需在你已登录 GitHub 的环境中执行：

```bash
cd "C:/Users/Administrator/Desktop/MT/投稿文件夹/Code"

# 方式 A：先在 GitHub 网页新建空仓库（不要勾选 README/LICENSE），再用两条命令关联
git remote add origin https://github.com/<你的账号>/<仓库名>.git
git branch -M main
git push -u origin main

# 方式 B：已安装 gh 并登录的情况下一步完成
# gh repo create <仓库名> --public --source=. --remote=origin --push
```

推送前请确认 `.gitignore` 生效：

```bash
git status --short          # 应只显示已跟踪文件，无 csv/大文件
git ls-files | grep -E "\.csv$"   # 应只出现 outputs/Table3_qvalues.csv
```

## 三、Zenodo 归档获取 DOI

1. 用 GitHub 账号登录 https://zenodo.org，进入 Settings → GitHub，开启目标仓库的开关。
2. 回到仓库页面，在 GitHub 上创建一个 Release，tag 用 `v1.0.0`。
3. Zenodo 会自动归档该 Release，并在仓库页显示两个 DOI：
   - **Concept DOI**：指向所有版本，用这个。
   - **Version DOI**：指向 v1.0.0 这一版，也可用，但换版本后会变。
4. 复制形如 `10.5281/zenodo.1234567` 的 DOI。

## 四、回填 DOI 到全部文件

把 DOI 填入环境变量后重跑两个构建脚本，Data Availability Statement、Cover letter  
与投稿清单会同步更新，不会残留占位符：

```bash
cd "C:/Users/Administrator/Desktop/MT/投稿文件夹/Code/03_build"

export ARCHIVE_DOI="10.5281/zenodo.1234567"
python build_v3_manuscript.py
python build_v3_deliverables.py
```

同时手工替换 `Code/CITATION.cff` 中三处占位符：

```yaml
doi: "10.5281/zenodo.1234567"
url: "https://doi.org/10.5281/zenodo.1234567"
repository-code: "https://github.com/<账号>/<仓库名>"
```

然后提交并推送第二版：

```bash
cd "C:/Users/Administrator/Desktop/MT/投稿文件夹/Code"
git add -A && git commit -m "chore: record archived release DOI"
git push
```

## 五、校验清单

- [ ] `git ls-files` 中无个体级数据文件
- [ ] GitHub 仓库设为 public
- [ ] Zenodo 已归档 `v1.0.0`，且 DOI 可解析（浏览器打开 https://doi.org/<DOI>）
- [ ] 重跑后 `Manuscript_v3.docx` 中 Data Availability Statement 含 `https://doi.org/10.5281/zenodo.`
- [ ] `Cover_Letter_v3.docx` 与 `Submission_Checklist_v3.docx` 中无 "pending"/"待" 表述残留
- [ ] `CITATION.cff` 三处占位符已替换（`REPOSITORY_URL_PLACEHOLDER`、两处 `DOI_PLACEHOLDER`）
