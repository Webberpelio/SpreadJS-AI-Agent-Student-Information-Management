import GC from "@grapecity-software/spread-sheets";
import type { SpreadWorkbook } from "@/lib/agent/types";
import { safe, withSuspend } from "@/lib/spreadjs/bridge/internal";
import studentRecords from "@/lib/mock-data/student-records.json";

export type StudentTemplateView = "student_info" | "student_scores";

export interface LoadStudentTemplateInput {
	view: StudentTemplateView;
	grade: string;
}

interface StudentInfoRecord {
	studentId: string;
	name: string;
	gender: string;
	className: string;
	major: string;
	admissionDate: string;
	phone: string;
	guardian: string;
	guardianPhone: string;
	dormitory: string;
}

interface StudentScoreRecord {
	studentId: string;
	name: string;
	className: string;
	chinese: number;
	math: number;
	english: number;
	physics: number;
	chemistry: number;
}

interface GradeDataset {
	studentInfo: StudentInfoRecord[];
	studentScores: StudentScoreRecord[];
}

const TARGET_RECORD_COUNT = 30;
const NAME_SUFFIXES = [
	"一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
	"甲", "乙", "丙", "丁", "戊", "己", "庚", "辛", "壬", "癸",
];

const INFO_HEADERS = [
	"学号",
	"姓名",
	"性别",
	"班级",
	"专业",
	"入学日期",
	"联系电话",
	"监护人",
	"监护人电话",
	"宿舍",
] as const;

const SCORE_HEADERS = [
	"学号",
	"姓名",
	"班级",
	"语文",
	"数学",
	"英语",
	"物理",
	"化学",
	"总分",
	"排名",
] as const;

const TITLE_BG = "#0f766e";
const TITLE_FG = "#ffffff";
const SUBTITLE_BG = "#ecfeff";
const META_LABEL_BG = "#f0f9ff";
const META_VALUE_BG = "#ffffff";
const INFO_TABLE_THEME = GC.Spread.Sheets.Tables.TableThemes.medium2;
const SCORE_TABLE_THEME = GC.Spread.Sheets.Tables.TableThemes.medium4;

function clampScore(value: number) {
	return Math.max(60, Math.min(150, value));
}

function normalizeGrade(grade: string): string {
	const match = grade.match(/\d{4}/);
	return match ? match[0] : grade.trim();
}

function uniqueCount(values: string[]): number {
	return new Set(values).size;
}

function expandGradeDataset(grade: string, dataset: GradeDataset): GradeDataset {
	if (
		dataset.studentInfo.length >= TARGET_RECORD_COUNT &&
		dataset.studentScores.length >= TARGET_RECORD_COUNT
	) {
		return dataset;
	}

	const infoSeeds = dataset.studentInfo;
	const scoreSeeds = dataset.studentScores;

	const studentInfo = Array.from({ length: TARGET_RECORD_COUNT }, (_, index) => {
		const seed = infoSeeds[index % infoSeeds.length];
		const batch = Math.floor(index / infoSeeds.length);
		const studentNo = index + 1;
		const classNo = Math.floor(index / 10) + 1;

		return {
			...seed,
			studentId: `${grade}${String(studentNo).padStart(3, "0")}`,
			name: `${seed.name}${NAME_SUFFIXES[batch] ?? String(batch + 1)}`,
			className: `${grade}级${classNo}班`,
			phone: `138${grade.slice(2)}${String(1000 + studentNo).padStart(4, "0")}`,
			guardian: `${seed.guardian}${NAME_SUFFIXES[batch] ?? String(batch + 1)}`,
			guardianPhone: `139${grade.slice(2)}${String(2000 + studentNo).padStart(4, "0")}`,
			dormitory: `${String.fromCharCode(64 + classNo)}-${String(100 + studentNo).padStart(3, "0")}`,
		};
	});

	const studentScores = studentInfo.map((info, index) => {
		const seed = scoreSeeds[index % scoreSeeds.length];
		const offset = (index % 9) - 4;

		return {
			studentId: info.studentId,
			name: info.name,
			className: info.className,
			chinese: clampScore(seed.chinese + offset),
			math: clampScore(seed.math + ((index * 2) % 11) - 5),
			english: clampScore(seed.english + ((index * 3) % 9) - 4),
			physics: clampScore(seed.physics + ((index * 4) % 7) - 3),
			chemistry: clampScore(seed.chemistry + ((index * 5) % 7) - 3),
		};
	});

	return { studentInfo, studentScores };
}

const DATASET = Object.fromEntries(
	Object.entries(studentRecords as Record<string, GradeDataset>).map(([grade, dataset]) => [
		grade,
		expandGradeDataset(grade, dataset),
	]),
) as Record<string, GradeDataset>;

function createSingleSheet(workbook: SpreadWorkbook, sheetName: string) {
	workbook.suspendPaint();
	try {
		const sheet = new GC.Spread.Sheets.Worksheet(sheetName);
		workbook.addSheet(0, sheet);

		while (workbook.getSheetCount() > 1) {
			workbook.removeSheet(workbook.getSheetCount() - 1);
		}

		workbook.setActiveSheet(sheetName);
		return workbook.getActiveSheet();
	} finally {
		workbook.resumePaint();
	}
}

function writeMatrix(
	sheet: GC.Spread.Sheets.Worksheet,
	startRow: number,
	startCol: number,
	rows: Array<Array<string | number>>,
) {
	for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
		const row = rows[rowIndex];
		for (let colIndex = 0; colIndex < row.length; colIndex++) {
			sheet.setValue(startRow + rowIndex, startCol + colIndex, row[colIndex]);
		}
	}
}

function styleTitle(
	sheet: GC.Spread.Sheets.Worksheet,
	colCount: number,
	title: string,
	subtitle: string,
) {
	sheet.addSpan(0, 0, 1, colCount);
	sheet.addSpan(1, 0, 1, colCount);
	sheet.setValue(0, 0, title);
	sheet.setValue(1, 0, subtitle);

	sheet.getRange(0, 0, 1, colCount)
		.backColor(TITLE_BG)
		.foreColor(TITLE_FG)
		.fontWeight("bold")
		.fontSize("18pt")
		.hAlign(GC.Spread.Sheets.HorizontalAlign.center)
		.vAlign(GC.Spread.Sheets.VerticalAlign.center);

	sheet.getRange(1, 0, 1, colCount)
		.backColor(SUBTITLE_BG)
		.foreColor("#0f172a")
		.fontSize("10pt")
		.hAlign(GC.Spread.Sheets.HorizontalAlign.center)
		.vAlign(GC.Spread.Sheets.VerticalAlign.center);

	sheet.setRowHeight(0, 34);
	sheet.setRowHeight(1, 24);
}

function styleMetaBlock(
	sheet: GC.Spread.Sheets.Worksheet,
	labelCells: Array<[number, number, string]>,
	valueCells: Array<[number, number, string | number]>,
) {
	for (const [row, col, label] of labelCells) {
		sheet.setValue(row, col, label);
		sheet.getRange(row, col, 1, 1)
			.backColor(META_LABEL_BG)
			.fontWeight("bold");
	}

	for (const [row, col, value] of valueCells) {
		sheet.setValue(row, col, value);
		sheet.getRange(row, col, 1, 1).backColor(META_VALUE_BG);
	}
}

function autoFitColumns(sheet: GC.Spread.Sheets.Worksheet, colCount: number) {
	for (let col = 0; col < colCount; col++) {
		sheet.autoFitColumn(col);
	}
}

function renderStudentInfoSheet(
	sheet: GC.Spread.Sheets.Worksheet,
	grade: string,
	records: StudentInfoRecord[],
) {
	const colCount = INFO_HEADERS.length;
	const dataStartRow = 5;

	withSuspend(sheet, () => {
		styleTitle(
			sheet,
			colCount,
			`${grade}级学生信息`,
			"",
		);

		styleMetaBlock(
			sheet,
			[
				[3, 0, "年级"],
				[3, 2, "学生人数"],
				[3, 4, "班级数"],
				[3, 6, "模板类型"],
			],
			[
				[3, 1, `${grade}级`],
				[3, 3, records.length],
				[3, 5, uniqueCount(records.map((item) => item.className))],
				[3, 7, "学生信息"],
			],
		);

		const dataRows = records.map((item) => [
			item.studentId,
			item.name,
			item.gender,
			item.className,
			item.major,
			item.admissionDate,
			item.phone,
			item.guardian,
			item.guardianPhone,
			item.dormitory,
		]);

		writeMatrix(sheet, dataStartRow, 0, [Array.from(INFO_HEADERS), ...dataRows]);

		sheet.tables.add(
			`StudentInfoTable_${grade}`,
			dataStartRow,
			0,
			dataRows.length + 1,
			colCount,
			INFO_TABLE_THEME,
		);

		const widths = [96, 76, 58, 96, 120, 96, 106, 80, 112, 72];
		widths.forEach((width, index) => sheet.setColumnWidth(index, width));
		autoFitColumns(sheet, colCount);
		sheet.frozenRowCount(dataStartRow + 1);
		sheet.setActiveCell(dataStartRow + 1, 0);
	});
}

function renderStudentScoreSheet(
	sheet: GC.Spread.Sheets.Worksheet,
	grade: string,
	records: StudentScoreRecord[],
) {
	const colCount = SCORE_HEADERS.length;
	const dataStartRow = 6;
	const normalizedRows = records
		.map((item) => ({
			...item,
			total: item.chinese + item.math + item.english + item.physics + item.chemistry,
		}))
		.sort((left, right) => right.total - left.total)
		.map((item, index) => ({
			...item,
			rank: index + 1,
		}));

	const averageTotal = normalizedRows.length
		? Math.round(
			normalizedRows.reduce((sum, item) => sum + item.total, 0) / normalizedRows.length,
		)
		: 0;

	withSuspend(sheet, () => {
		styleTitle(
			sheet,
			colCount,
			`${grade}级学生成绩`,
			"",
		);

		styleMetaBlock(
			sheet,
			[
				[3, 0, "年级"],
				[3, 2, "学生人数"],
				[3, 4, "平均总分"],
				[3, 6, "最高总分"],
				[4, 0, "模板类型"],
				[4, 2, "榜首学生"],
			],
			[
				[3, 1, `${grade}级`],
				[3, 3, normalizedRows.length],
				[3, 5, averageTotal],
				[3, 7, normalizedRows[0]?.total ?? 0],
				[4, 1, "学生成绩"],
				[4, 3, normalizedRows[0]?.name ?? "-"],
			],
		);

		const dataRows = normalizedRows.map((item) => [
			item.studentId,
			item.name,
			item.className,
			item.chinese,
			item.math,
			item.english,
			item.physics,
			item.chemistry,
			item.total,
			item.rank,
		]);

		writeMatrix(sheet, dataStartRow, 0, [Array.from(SCORE_HEADERS), ...dataRows]);

		sheet.tables.add(
			`StudentScoreTable_${grade}`,
			dataStartRow,
			0,
			dataRows.length + 1,
			colCount,
			SCORE_TABLE_THEME,
		);

		sheet.getRange(dataStartRow + 1, 3, dataRows.length, 7)
			.hAlign(GC.Spread.Sheets.HorizontalAlign.center)
			.formatter("0");

		const widths = [96, 76, 96, 62, 62, 62, 62, 62, 72, 62];
		widths.forEach((width, index) => sheet.setColumnWidth(index, width));
		autoFitColumns(sheet, colCount);
		sheet.frozenRowCount(dataStartRow + 1);
		sheet.setActiveCell(dataStartRow + 1, 0);
	});
}

export function loadStudentTemplate(workbook: SpreadWorkbook, input: LoadStudentTemplateInput) {
	return safe(() => {
		const grade = normalizeGrade(input.grade);
		const dataset = DATASET[grade];

		if (!dataset) {
			throw new Error(
				`未找到 ${grade} 级模拟数据，可用年级: ${Object.keys(DATASET).join("、")}`,
			);
		}

		const sheetName =
			input.view === "student_info"
				? `${grade}级学生信息`
				: `${grade}级学生成绩`;

		const sheet = createSingleSheet(workbook, sheetName);

		if (input.view === "student_info") {
			renderStudentInfoSheet(sheet, grade, dataset.studentInfo);
		} else {
			renderStudentScoreSheet(sheet, grade, dataset.studentScores);
		}

		return {
			grade,
			view: input.view,
			sheetName,
			recordCount:
				input.view === "student_info"
					? dataset.studentInfo.length
					: dataset.studentScores.length,
			availableGrades: Object.keys(DATASET),
		};
	});
}
