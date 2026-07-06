import { z } from "zod/v4";
import type { ToolDef } from "../../types";

const inputSchema = z.object({
	view: z
		.enum(["student_info", "student_scores"])
		.describe('模板类型：`student_info` 表示学生信息，`student_scores` 表示学生成绩'),
	grade: z
		.string()
		.describe('年级，例如 `2025`、`2025级`、`2026级`'),
});

const loadStudentTemplateTool: ToolDef<z.infer<typeof inputSchema>> = {
	name: "load_student_template",
	displayName: "加载学生业务模板",
	description:
		"加载业务系统预置的学生信息或学生成绩模板，并自动填充对应年级的模拟数据。适用于类似“查看2025级学生信息”或“查看2026级学生成绩”的请求。",
	inputSchema,
	handler: async (workbook, input) => {
		const { loadStudentTemplate } = await import("@/lib/business/student-template");
		return loadStudentTemplate(workbook, input);
	},
};

export default loadStudentTemplateTool;
