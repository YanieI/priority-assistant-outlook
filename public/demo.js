/** Fixed V1.9 teaching data. Never presented as a real connected mailbox. */
export const DEMO_NOW = '2026-10-28T08:00:00+08:00';
export const demoEmails = [
  { id: 'demo-research-draft', subject: '调研材料初稿安排', sender: '课题组导师', receivedAt: '2026-10-28T07:50:00+08:00', category: '科研', urgency: 'gray', focus: true,
    summary: '请准备调研材料初稿，具体提交时间另行通知。', evidence: '具体提交时间另行通知', reason: '调研材料需要你准备，但邮件未给出提交日期或时刻，需向导师确认。',
    body: '小林同学：\n\n请准备调研材料初稿，整理近期阅读的论文与研究问题。具体提交时间另行通知。\n\n可以先整理已有材料，有问题及时与我联系。\n\n课题组导师', source: 'demo' },
  { id: 'demo-open-day', subject: '学院开放日活动预告', sender: '学院办公室', receivedAt: '2026-10-28T07:45:00+08:00', category: '学院活动', urgency: 'green', focus: false,
    summary: '11 月 2 日学院开放日，留意后续安排。', evidence: '11 月 2 日举办学院开放日', reason: '这是活动预告，尚无需要你确认的职责或迫近提交期限。',
    body: '各位同学：\n\n学院计划于 11 月 2 日举办学院开放日，欢迎感兴趣的同学参加。具体日程与参加方式将另行通知。\n\n本邮件仅为活动预告，无需回复。\n\n学院办公室', source: 'demo' },
  { id: 'demo-meeting-update', subject: '课题组会议时间调整', sender: '课题组秘书', receivedAt: '2026-10-28T07:30:00+08:00', category: '科研', urgency: 'red', focus: true,
    summary: '今天组会提前至 09:00，地点不变。', evidence: '今天（10 月 28 日）的课题组会议从原定 10:00 提前至 09:00', reason: '组会将在示例时间的一小时后开始；这封更新通知替代原定 10:00 的安排。',
    body: '各位课题组成员：\n\n今天（10 月 28 日）的课题组会议从原定 10:00 提前至 09:00，地点不变，仍在科研楼 302。\n\n请按新的时间准时参加，并准备简要汇报。\n\n课题组秘书', source: 'demo' },
  { id: 'demo-conference', subject: '学术会议征稿资讯', sender: '科研资讯', receivedAt: '2026-10-27T15:30:00+08:00', category: '学术会议', urgency: 'green', focus: true,
    summary: '公开征稿资讯，供感兴趣的同学参考。', evidence: '供感兴趣的同学参考，不要求提交或回复', reason: '这是一封参考资讯；与科研有关，但未给你分配投稿任务。',
    body: '各位同学：\n\n本期分享人机交互领域的公开征稿资讯，供感兴趣的同学参考，不要求提交或回复。\n\n如计划投稿，请自行查看会议官网的具体要求与截止日期。\n\n科研资讯', source: 'demo' },
  { id: 'demo-meeting-original', subject: '课题组会议通知', sender: '课题组秘书', receivedAt: '2026-10-27T11:00:00+08:00', category: '科研', urgency: 'green', focus: false,
    summary: '课题组会议原定于 10 月 28 日 10:00，已有后续改期通知。', evidence: '10 月 28 日 10:00 在科研楼 302 召开课题组会议', reason: '原通知用于核对改期；当前时间以 10 月 28 日收到的 09:00 更新为准。',
    body: '各位课题组成员：\n\n原定于 10 月 28 日 10:00 在科研楼 302 召开课题组会议。请准备近期工作进展。\n\n如有调整，我们会发送补充通知。\n\n课题组秘书', source: 'demo' },
  { id: 'demo-database', subject: '数据库课程作业提交提醒', sender: '课程助教', receivedAt: '2026-10-27T10:00:00+08:00', category: '课程', urgency: 'yellow', focus: true,
    summary: '10 月 30 日 17:00 前通过课程平台提交。', evidence: '10 月 30 日 17:00 前通过课程平台提交', reason: '邮件明确给出了提交期限，距离示例时间还有两天，需要安排完成与提交。',
    body: '各位同学：\n\n请将数据库课程作业于 10 月 30 日 17:00 前通过课程平台提交。提交内容包括作业报告与相关代码。\n\n提交后请检查平台回执。若有疑问，请联系课程助教。\n\n课程助教', source: 'demo' }
];
export const demoTasks = [
  { id: 'demo-task-meeting', title: '参加课题组会议', dueAt: '2026-10-28T09:00:00+08:00', previousDueAt: '2026-10-28T10:00:00+08:00', status: 'pending', sourceIds: ['demo-meeting-original', 'demo-meeting-update'], reminderAt: null },
  { id: 'demo-task-database', title: '提交数据库课程作业', dueAt: '2026-10-30T17:00:00+08:00', previousDueAt: null, status: 'pending', sourceIds: ['demo-database'], reminderAt: null },
  { id: 'demo-task-draft', title: '准备调研材料初稿', dueAt: null, previousDueAt: null, status: 'pending', sourceIds: ['demo-research-draft'], reminderAt: null }
];
