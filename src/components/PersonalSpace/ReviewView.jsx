import React, { useState, useMemo, useEffect, useCallback, forwardRef, useImperativeHandle } from 'react';
import { format, startOfWeek, endOfWeek, getISOWeek } from 'date-fns';
import ExcelJS from 'exceljs';
import { CalendarDays } from 'lucide-react';
import { getCachedApexTimesheetData, subscribeApexTimesheetData, fetchApexTimesheetData } from '../../services/apexTimesheetCache';
import { getWeeksForMonth, isRecordInTimeRange, filterRecordByDateRange } from '../../utils/timeUtils';
import { getCanonicalName } from '../../utils/userUtils';
import { toFilterArray, matchesValueInFilter, matchesUserInFilter } from '../../utils/filterUtils';
import { useAuth } from '../../context/AuthContext';

const getTaskTypeTextStyle = (typeStr) => {
  const t = (typeStr || '').toUpperCase();
  if (t.includes('MODELLING')) return 'text-sky-600 dark:text-sky-400';
  if (t.includes('PT') || t.includes('REO')) return 'text-amber-600 dark:text-amber-400';
  if (t.includes('CHECK') || t.includes('QA') || t.includes('QC')) return 'text-rose-600 dark:text-rose-400';
  if (t.includes('SLAB') || t.includes('DESIGN')) return 'text-emerald-600 dark:text-emerald-400';
  if (t.includes('LATERAL') || t.includes('ETABS')) return 'text-purple-600 dark:text-purple-400';
  if (t.includes('MANAGEMENT') || t.includes('TRAINING') || t.includes('R&D')) return 'text-indigo-600 dark:text-indigo-400';
  return 'text-[var(--text-main)]';
};

const toArgb = (hex, fallback = 'FF1E293B') => {
  if (!hex || typeof hex !== 'string') return fallback;
  const clean = hex.trim().replace('#', '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `FF${clean.toUpperCase()}`;
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return `FF${clean.split('').map(c => c + c).join('').toUpperCase()}`;
  }
  return fallback;
};

const getTaskTypeArgb = (typeStr) => {
  const t = (typeStr || '').toUpperCase();
  if (t.includes('MODELLING')) return 'FF0284C7';
  if (t.includes('PT') || t.includes('REO')) return 'FFD97706';
  if (t.includes('CHECK') || t.includes('QA') || t.includes('QC')) return 'FFE11D48';
  if (t.includes('SLAB') || t.includes('DESIGN')) return 'FF059669';
  if (t.includes('LATERAL') || t.includes('ETABS')) return 'FF9333EA';
  if (t.includes('MANAGEMENT') || t.includes('TRAINING') || t.includes('R&D')) return 'FF4F46E5';
  return 'FF1E293B';
};

const ReviewView = forwardRef(({
  filteredData = [],
  currentDate,
  timeRange = 'week',
  selectedWeeks = [],
  customDateRange,
  getProjectColor,
  rawUsers = [],
  userTeamByName = {},
  dashboardProjects = [],
  dashboardUsers = [],
  selectedTeam = [],
  selectedProject = [],
  selectedUser = [],
  searchQuery = ''
}, ref) => {
  const { user } = useAuth();
  const today = currentDate || new Date();
  const currentWeek = getISOWeek(today);
  const currentYear = today.getFullYear();
  const currentMonday = startOfWeek(today, { weekStartsOn: 1 });
  const weekDates = useMemo(() => {
    const end = endOfWeek(today, { weekStartsOn: 1 });
    return [currentMonday, end];
  }, [currentMonday, today]);

  const monthWeeks = useMemo(() => {
    if (timeRange !== 'month') return [];
    return getWeeksForMonth(today.getFullYear(), today.getMonth());
  }, [timeRange, today]);

  const [timesheetRecords, setTimesheetRecords] = useState(() => getCachedApexTimesheetData()?.timesheetRecords || []);
  const [timesheetTypes, setTimesheetTypes] = useState(() => getCachedApexTimesheetData()?.timesheetTypes || []);
  const [apexUsers, setApexUsers] = useState(() => getCachedApexTimesheetData()?.apexUsers || []);
  const [apexProjects, setApexProjects] = useState(() => getCachedApexTimesheetData()?.apexProjects || []);

  useEffect(() => {
    if (!getCachedApexTimesheetData()?.timesheetRecords?.length) {
      fetchApexTimesheetData().then(data => {
        if (data) {
          setTimesheetRecords(data.timesheetRecords || []);
          setTimesheetTypes(data.timesheetTypes || []);
          setApexUsers(data.apexUsers || []);
          setApexProjects(data.apexProjects || []);
        }
      });
    }

    const unsub = subscribeApexTimesheetData(data => {
      if (data) {
        setTimesheetRecords(data.timesheetRecords || []);
        setTimesheetTypes(data.timesheetTypes || []);
        setApexUsers(data.apexUsers || []);
        setApexProjects(data.apexProjects || []);
      }
    });

    return () => unsub();
  }, []);

  const timeSheetTypeMap = useMemo(() => {
    const map = {};
    (timesheetTypes || []).forEach(t => {
      if (t.id) map[t.id] = t.type;
    });
    return map;
  }, [timesheetTypes]);

  const userMap = useMemo(() => {
    const map = {};
    (rawUsers || []).forEach(u => { if (u.id) map[u.id] = u; });
    (dashboardUsers || []).forEach(u => { if (u.id && !map[u.id]) map[u.id] = u; });
    (apexUsers || []).forEach(u => { if (u.id && !map[u.id]) map[u.id] = u; });
    return map;
  }, [rawUsers, dashboardUsers, apexUsers]);

  const projectMap = useMemo(() => {
    const map = {};
    (dashboardProjects || []).forEach(p => { if (p.id) map[p.id] = p; });
    (apexProjects || []).forEach(p => { if (p.id && !map[p.id]) map[p.id] = p; });
    return map;
  }, [dashboardProjects, apexProjects]);

  // Aggregate APEX_TimeSheet hours and task types per (userName, projectCode) for the selected period
  const timesheetLookup = useMemo(() => {
    const lookup = {};
    const weekRecords = (timesheetRecords || []).filter(r =>
      isRecordInTimeRange(r.week, r.year, today, timeRange, monthWeeks, selectedWeeks, customDateRange)
    );

    const selProjs = toFilterArray(selectedProject).map(p => p.toLowerCase());
    const q = (searchQuery || '').trim().toLowerCase();

    weekRecords.forEach(record => {
      const userObj = userMap[record.user_id];
      const projObj = projectMap[record.project_id];

      const userLoc = (userObj?.location || '').toString().toLowerCase();
      if (userLoc.includes('aus') || userLoc.includes('australia')) return;

      const rawUserName = (userObj?.name || userObj?.full_name || record.user_id || 'Unknown').toString().trim();
      const userName = getCanonicalName(rawUserName);
      let teamName = (userObj?.team || userTeamByName?.[userName.toLowerCase()] || userTeamByName?.[rawUserName.toLowerCase()] || 'UNASSIGNED').toString().trim().toUpperCase();
      if (!teamName || teamName === 'UNASSIGNED TEAM') teamName = 'UNASSIGNED';

      const baseProjectCode = (projObj?.key || projObj?.code || projObj?.name || 'UNASSIGNED').toString().trim().toUpperCase();
      const taskType = (timeSheetTypeMap[record.kind] || '').toString().trim().toUpperCase();

      // Phân tách APEX thành 3 project code: APEX, APEX ANNUAL LEAVE, APEX FREE
      let projectCode = baseProjectCode;
      if (baseProjectCode === 'APEX') {
        if (taskType.includes('LEARNING')) {
          projectCode = 'APEX FREE';
        } else if (taskType.includes('ANNUAL LEAVE') || taskType.includes('LEAVE')) {
          projectCode = 'APEX ANNUAL LEAVE';
        } else {
          projectCode = 'APEX';
        }
      }

      let rowHours = 0;
      if (timeRange === 'date_range' && customDateRange?.startDate && customDateRange?.endDate) {
        const { totalHours, hasOverlap } = filterRecordByDateRange(record, customDateRange.startDate, customDateRange.endDate);
        if (!hasOverlap && totalHours <= 0) return;
        rowHours = totalHours;
      } else {
        rowHours =
          (Number(record.mon) || 0) +
          (Number(record.tue) || 0) +
          (Number(record.wed) || 0) +
          (Number(record.thu) || 0) +
          (Number(record.fri) || 0) +
          (Number(record.sat) || 0) +
          (Number(record.sun) || 0);
      }

      if (rowHours <= 0 && !taskType) return;

      // Check RBAC + Toolbar filters for APEX / APEX ANNUAL LEAVE / APEX FREE records
      const isApexSpecial = projectCode === 'APEX' || projectCode === 'APEX ANNUAL LEAVE' || projectCode === 'APEX FREE';
      let passesFilters = true;
      if (isApexSpecial) {
        if (!user?.isAdmin) {
          const uTeam = (user?.team || '').toString().trim().toLowerCase();
          const uName = (user?.name || '').toLowerCase();
          if (teamName.toLowerCase() !== uTeam && userName.toLowerCase() !== uName) {
            passesFilters = false;
          }
        }
        if (passesFilters && !matchesValueInFilter(teamName, selectedTeam)) passesFilters = false;
        if (passesFilters && selProjs.length > 0) {
          const matchProj = selProjs.some(selP =>
            projectCode.toLowerCase() === selP || baseProjectCode.toLowerCase() === selP
          );
          if (!matchProj) passesFilters = false;
        }
        if (passesFilters && !matchesUserInFilter(rawUserName, selectedUser) && !matchesUserInFilter(userName, selectedUser)) {
          passesFilters = false;
        }
        if (passesFilters && q) {
          const matchSearch = userName.toLowerCase().includes(q) ||
            projectCode.toLowerCase().includes(q) ||
            taskType.toLowerCase().includes(q) ||
            teamName.toLowerCase().includes(q);
          if (!matchSearch) passesFilters = false;
        }
      }

      const key = `${userName.toLowerCase()}|||${projectCode}`;
      if (!lookup[key]) {
        lookup[key] = {
          userName,
          teamName,
          projectCode,
          projectFullName: projectCode === 'APEX ANNUAL LEAVE'
            ? 'Apex Annual Leave : Annual Leave'
            : projectCode === 'APEX FREE'
            ? 'APEX FREE (Learning)'
            : (projObj?.name || projectCode),
          hours: 0,
          taskTypes: new Set(),
          taskTypeHours: {},
          isApexSpecial,
          passesFilters
        };
      }
      lookup[key].hours += rowHours;
      if (taskType) {
        lookup[key].taskTypes.add(taskType);
        lookup[key].taskTypeHours[taskType] = (lookup[key].taskTypeHours[taskType] || 0) + rowHours;
      } else {
        lookup[key].taskTypeHours['-'] = (lookup[key].taskTypeHours['-'] || 0) + rowHours;
      }
    });

    return lookup;
  }, [timesheetRecords, timeSheetTypeMap, userMap, projectMap, userTeamByName, today, timeRange, monthWeeks, selectedWeeks, customDateRange, selectedTeam, selectedProject, selectedUser, searchQuery, user]);

  // Group filteredData by Team -> User -> Project Code -> Task Type -> Tasks
  const reviewData = useMemo(() => {
    const teamMap = {};

    const ensureEntry = (teamName, userName, projectCode, projectFullName, tsHours, hasTaskRows = true) => {
      if (!teamMap[teamName]) teamMap[teamName] = {};
      if (!teamMap[teamName][userName]) teamMap[teamName][userName] = {};
      if (!teamMap[teamName][userName][projectCode]) {
        teamMap[teamName][userName][projectCode] = {
          fullName: projectFullName,
          timesheetHours: tsHours || 0,
          hasTaskRows,
          taskTypes: {},
          taskTypeTimesheetMap: {}
        };
      }
      return teamMap[teamName][userName][projectCode];
    };

    (filteredData || []).forEach(t => {
      const rawUser = t.userName || 'UNKNOWN';
      const userName = getCanonicalName(rawUser);
      let teamName = (t.team || '').toString().trim().toUpperCase();
      if (!teamName || teamName === 'UNASSIGNED' || teamName === 'UNASSIGNED TEAM') {
        teamName = (userTeamByName?.[userName.toLowerCase()] || userTeamByName?.[rawUser.toLowerCase()] || 'UNASSIGNED').toString().trim().toUpperCase();
      }

      const projObj = t.project_id ? projectMap[t.project_id] : null;
      const baseProjectCode = (projObj?.key || projObj?.code || t.project || 'UNASSIGNED').toString().trim().toUpperCase();
      const explicitType = (t._raw?.task_type || t._raw?.type || '').toString().trim().toUpperCase();
      const taskNameUpper = (t.taskName || '').toString().trim().toUpperCase();

      let projectCode = baseProjectCode;
      if (baseProjectCode === 'APEX') {
        if (explicitType.includes('LEARNING') || taskNameUpper.includes('LEARNING')) {
          projectCode = 'APEX FREE';
        } else if (explicitType.includes('ANNUAL LEAVE') || explicitType.includes('LEAVE') || taskNameUpper.includes('ANNUAL LEAVE') || taskNameUpper.includes('LEAVE')) {
          projectCode = 'APEX ANNUAL LEAVE';
        } else {
          projectCode = 'APEX';
        }
      }

      const projectFullName = projectCode === 'APEX ANNUAL LEAVE'
        ? 'Apex Annual Leave : Annual Leave'
        : projectCode === 'APEX FREE'
        ? 'APEX FREE (Learning)'
        : (projObj?.name || projectCode);

      const tsKey = `${userName.toLowerCase()}|||${projectCode}`;
      const tsInfo = timesheetLookup[tsKey];

      const tsTypes = tsInfo && tsInfo.taskTypes.size > 0 ? [...tsInfo.taskTypes].join(', ') : '';
      const taskType = explicitType || tsTypes || '-';

      const planHours =
        t.hours_planned !== undefined && t.hours_planned !== null && !isNaN(Number(t.hours_planned)) && Number(t.hours_planned) > 0
          ? Number(t.hours_planned)
          : (t.t1 && Number(t.t1) > 0 ? Number(t.t1) / 3600 : 0);

      const userHours =
        t.hours_complete !== undefined && t.hours_complete !== null && !isNaN(Number(t.hours_complete)) && Number(t.hours_complete) > 0
          ? Number(t.hours_complete)
          : (t.t2 && Number(t.t2) > 0 ? Number(t.t2) / 3600 : (t.t3 && Number(t.t3) > 0 ? Number(t.t3) / 3600 : 0));

      const projEntry = ensureEntry(teamName, userName, projectCode, projectFullName, tsInfo?.hours || 0);
      if (!projEntry.taskTypes[taskType]) {
        projEntry.taskTypes[taskType] = [];
      }

      projEntry.taskTypes[taskType].push({
        id: t.id,
        taskType,
        taskName: t.taskName || '-',
        planHours,
        userHours
      });
    });

    // Bổ sung các bản ghi TimeSheet cho 3 project code: APEX, APEX ANNUAL LEAVE, APEX FREE (nếu chưa có trong APEX_Task)
    Object.values(timesheetLookup).forEach(tsEntry => {
      if (!tsEntry.isApexSpecial || !tsEntry.passesFilters) return;
      const { teamName, projectCode, projectFullName, userName, hours, taskTypeHours } = tsEntry;
      if (!teamMap[teamName]?.[userName]?.[projectCode]) {
        const projEntry = ensureEntry(teamName, userName, projectCode, projectFullName, hours, false);
        const typeEntries = Object.entries(taskTypeHours || {});
        if (typeEntries.length > 0) {
          typeEntries.forEach(([ttName, ttHours]) => {
            projEntry.taskTypeTimesheetMap[ttName] = ttHours;
            projEntry.taskTypes[ttName] = [
              {
                id: `ts-${teamName}-${projectCode}-${userName}-${ttName}`,
                taskType: ttName,
                taskName: '-',
                planHours: 0,
                userHours: 0
              }
            ];
          });
        } else {
          projEntry.taskTypeTimesheetMap['-'] = hours;
          projEntry.taskTypes['-'] = [
            {
              id: `ts-${teamName}-${projectCode}-${userName}`,
              taskType: '-',
              taskName: '-',
              planHours: 0,
              userHours: 0
            }
          ];
        }
      }
    });

    let totalPlanHours = 0;
    let totalUserHours = 0;
    let totalTimesheetHours = 0;

    const teams = Object.entries(teamMap)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([teamName, usersObj]) => {
        const users = Object.entries(usersObj)
          .sort(([a], [b]) => a.localeCompare(b, 'vi', { sensitivity: 'base' }))
          .map(([userName, projectsObj]) => {
            const projects = Object.entries(projectsObj)
              .sort(([a], [b]) => a.localeCompare(b))
              .map(([projectCode, projEntry]) => {
                totalTimesheetHours += projEntry.timesheetHours;
                const taskTypes = Object.entries(projEntry.taskTypes)
                  .sort(([a], [b]) => a.localeCompare(b))
                  .map(([taskType, tasks]) => {
                    tasks.forEach(task => {
                      totalPlanHours += task.planHours;
                      totalUserHours += task.userHours;
                    });
                    return {
                      taskType,
                      tasks,
                      timesheetHours: projEntry.hasTaskRows ? null : (projEntry.taskTypeTimesheetMap?.[taskType] || 0),
                      rowSpan: tasks.length
                    };
                  });
                const totalRows = taskTypes.reduce((sum, tt) => sum + tt.rowSpan, 0);
                return {
                  name: projectCode,
                  fullName: projEntry.fullName,
                  timesheetHours: projEntry.timesheetHours,
                  hasTaskRows: projEntry.hasTaskRows,
                  taskTypes,
                  totalRows
                };
              });

            const totalRows = projects.reduce((sum, p) => sum + p.totalRows, 0);
            return {
              userName,
              projects,
              totalRows
            };
          });

        const totalRows = users.reduce((sum, u) => sum + u.totalRows, 0);
        return {
          name: teamName,
          users,
          totalRows
        };
      });

    return {
      teams,
      totalPlanHours,
      totalUserHours,
      totalTimesheetHours
    };
  }, [filteredData, userTeamByName, projectMap, timesheetLookup]);

const sanitizeSheetName = (name, usedNames) => {
  const cleaned = (name || 'User')
    .toString()
    .replace(/[:\\/?*[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim() || 'User';
  let candidate = cleaned.slice(0, 31);
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = ` (${counter++})`;
    candidate = `${cleaned.slice(0, 31 - suffix.length)}${suffix}`;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
};

  const handleExportExcel = useCallback(async () => {
    try {
      const wb = new ExcelJS.Workbook();

      const periodLabel = timeRange === 'week'
        ? `Week: W${currentWeek} (${format(weekDates[0], 'dd/MM/yyyy')} - ${format(weekDates[1], 'dd/MM/yyyy')}) | Year: ${currentYear}`
        : timeRange === 'month'
        ? `Month: ${format(today, 'MM/yyyy')} | Year: ${currentYear}`
        : timeRange === 'custom'
        ? `Custom Weeks: ${[...selectedWeeks].sort((a, b) => a - b).map(w => 'W' + w).join(', ')} | Year: ${currentYear}`
        : timeRange === 'date_range' && customDateRange?.startDate && customDateRange?.endDate
        ? `Date Range: ${customDateRange.startDate} to ${customDateRange.endDate}`
        : `Year: ${currentYear}`;

      const thinBorder = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
      };

      const buildReviewSheet = (sheetName, teamsList, totals) => {
        const ws = wb.addWorksheet(sheetName, {
          views: [{ state: 'frozen', ySplit: 4 }]
        });

        ws.columns = [
          { width: 18 }, // 1. TEAM
          { width: 22 }, // 2. PROJECT CODE
          { width: 24 }, // 3. USER
          { width: 22 }, // 4. TASK TYPE
          { width: 42 }, // 5. TASK NAME
          { width: 15 }, // 6. PLAN TIME
          { width: 15 }, // 7. USER TIME
          { width: 15 }, // 8. TIME SHEET
          { width: 14 }, // 9. POINT
          { width: 24 }  // 10. REVIEW
        ];

        // Title & Period rows
        const titleRow = ws.addRow(['APEX SOUTHERN CROSS ENGINEERING - REVIEW']);
        titleRow.height = 24;
        titleRow.getCell(1).font = { name: 'Segoe UI', size: 13, bold: true, color: { argb: 'FF0F172A' } };
        ws.mergeCells(1, 1, 1, 10);

        const periodRow = ws.addRow([periodLabel]);
        periodRow.height = 18;
        periodRow.getCell(1).font = { name: 'Segoe UI', size: 10, italic: true, color: { argb: 'FF475569' } };
        ws.mergeCells(2, 1, 2, 10);

        ws.addRow([]).height = 8;

        // Table Header (Row 4)
        const headers = ['TEAM', 'PROJECT CODE', 'USER', 'TASK TYPE', 'TASK NAME', 'PLAN TIME', 'USER TIME', 'TIME SHEET', 'POINT', 'REVIEW'];
        const headerRow = ws.addRow(headers);
        headerRow.height = 30;
        const headerColors = {
          6: 'FF059669', // PLAN TIME
          7: 'FF0284C7', // USER TIME
          8: 'FF4F46E5'  // TIME SHEET
        };
        headerRow.eachCell((cell, colNumber) => {
          cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: headerColors[colNumber] || 'FF0F172A' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
          cell.border = {
            ...thinBorder,
            bottom: { style: 'medium', color: { argb: 'FF94A3B8' } }
          };
          cell.alignment = {
            vertical: 'middle',
            horizontal: colNumber >= 6 ? 'center' : 'left'
          };
        });

        // Body rows + rowSpan merges matching the web table
        (teamsList || []).forEach(team => {
          const teamStartRow = ws.rowCount + 1;

          (team.users || []).forEach(u => {
            const userStartRow = ws.rowCount + 1;

            (u.projects || []).forEach(project => {
              const projStartRow = ws.rowCount + 1;
              const projColorHex = project.name === 'APEX ANNUAL LEAVE'
                ? '#f59e0b'
                : project.name === 'APEX FREE'
                ? '#06b6d4'
                : getProjectColor?.(project.name);
              const projArgb = toArgb(projColorHex, 'FF1E293B');

              (project.taskTypes || []).forEach(tt => {
                const ttStartRow = ws.rowCount + 1;
                const ttArgb = getTaskTypeArgb(tt.taskType);

                (tt.tasks || []).forEach((task, ki) => {
                  const rowBg = ki % 2 === 0 ? 'FFF8FAFC' : 'FFFFFFFF';
                  const row = ws.addRow([
                    team.name,
                    project.name,
                    u.userName,
                    tt.taskType,
                    task.taskName,
                    task.planHours > 0 ? Number(task.planHours.toFixed(2)) : '-',
                    task.userHours > 0 ? Number(task.userHours.toFixed(2)) : '-',
                    !project.hasTaskRows
                      ? (tt.timesheetHours > 0 ? Number(tt.timesheetHours.toFixed(2)) : '-')
                      : (project.timesheetHours > 0 ? Number(project.timesheetHours.toFixed(2)) : '-'),
                    '',
                    ''
                  ]);
                  row.height = 24;

                  row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
                    cell.border = thinBorder;
                    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBg } };
                    cell.alignment = {
                      vertical: 'middle',
                      horizontal: colNumber >= 6 && colNumber <= 9 ? 'center' : 'left',
                      wrapText: colNumber === 4 || colNumber === 5
                    };

                    if (colNumber === 1) {
                      cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FF6366F1' } };
                      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
                    } else if (colNumber === 2) {
                      cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: projArgb } };
                      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
                    } else if (colNumber === 3) {
                      cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FF0891B2' } };
                    } else if (colNumber === 4) {
                      cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: ttArgb } };
                    } else if (colNumber === 5) {
                      cell.font = { name: 'Segoe UI', size: 10, color: { argb: 'FF1E293B' } };
                    } else if (colNumber === 6) {
                      cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF059669' } };
                      if (typeof cell.value === 'number') cell.numFmt = '0.00"h"';
                    } else if (colNumber === 7) {
                      cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF0284C7' } };
                      if (typeof cell.value === 'number') cell.numFmt = '0.00"h"';
                    } else if (colNumber === 8) {
                      cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF4F46E5' } };
                      if (typeof cell.value === 'number') cell.numFmt = '0.00"h"';
                    } else {
                      cell.font = { name: 'Segoe UI', size: 10, color: { argb: 'FF1E293B' } };
                    }
                  });
                });

                const ttEndRow = ws.rowCount;
                if (ttEndRow > ttStartRow) {
                  ws.mergeCells(ttStartRow, 4, ttEndRow, 4);
                  if (!project.hasTaskRows) {
                    ws.mergeCells(ttStartRow, 8, ttEndRow, 8);
                  }
                }
              });

              const projEndRow = ws.rowCount;
              if (projEndRow > projStartRow) {
                ws.mergeCells(projStartRow, 2, projEndRow, 2);
                if (project.hasTaskRows) {
                  ws.mergeCells(projStartRow, 8, projEndRow, 8);
                }
              }
            });

            const userEndRow = ws.rowCount;
            if (userEndRow > userStartRow) {
              ws.mergeCells(userStartRow, 3, userEndRow, 3);
            }
          });

          const teamEndRow = ws.rowCount;
          if (teamEndRow > teamStartRow) {
            ws.mergeCells(teamStartRow, 1, teamEndRow, 1);
          }
        });

        // TOTAL Row
        const totalRow = ws.addRow([
          'TOTAL',
          '',
          '',
          '',
          '',
          Number((totals.totalPlanHours || 0).toFixed(2)),
          Number((totals.totalUserHours || 0).toFixed(2)),
          Number((totals.totalTimesheetHours || 0).toFixed(2)),
          '',
          ''
        ]);
        totalRow.height = 28;
        ws.mergeCells(totalRow.number, 1, totalRow.number, 5);
        totalRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
          cell.border = {
            ...thinBorder,
            top: { style: 'medium', color: { argb: 'FF94A3B8' } }
          };
          if (colNumber <= 5) {
            cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FF0F172A' } };
            cell.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colNumber === 6) {
            cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF059669' } };
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.numFmt = '0.00"h"';
          } else if (colNumber === 7) {
            cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF0284C7' } };
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.numFmt = '0.00"h"';
          } else if (colNumber === 8) {
            cell.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF4F46E5' } };
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.numFmt = '0.00"h"';
          } else {
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
          }
        });
      };

      // Group into per-user sheets (1 sheet = 1 user)
      const userMapForExport = new Map();
      (reviewData.teams || []).forEach(team => {
        (team.users || []).forEach(u => {
          if (!userMapForExport.has(u.userName)) {
            userMapForExport.set(u.userName, []);
          }
          userMapForExport.get(u.userName).push({
            name: team.name,
            users: [u]
          });
        });
      });

      const usedNames = new Set();
      if (userMapForExport.size === 0) {
        buildReviewSheet('Review', [], { totalPlanHours: 0, totalUserHours: 0, totalTimesheetHours: 0 });
      } else {
        userMapForExport.forEach((userTeams, userName) => {
          let totalPlanHours = 0;
          let totalUserHours = 0;
          let totalTimesheetHours = 0;
          userTeams.forEach(t => {
            t.users.forEach(u => {
              u.projects.forEach(p => {
                totalTimesheetHours += p.timesheetHours || 0;
                p.taskTypes.forEach(tt => {
                  tt.tasks.forEach(task => {
                    totalPlanHours += task.planHours || 0;
                    totalUserHours += task.userHours || 0;
                  });
                });
              });
            });
          });
          const sheetName = sanitizeSheetName(userName, usedNames);
          buildReviewSheet(sheetName, userTeams, { totalPlanHours, totalUserHours, totalTimesheetHours });
        });
      }

      const fileSuffix = timeRange === 'week'
        ? `W${currentWeek}_${currentYear}`
        : timeRange === 'month'
        ? `Thang_${today.getMonth() + 1}_${currentYear}`
        : timeRange === 'date_range' && customDateRange?.startDate && customDateRange?.endDate
        ? `${customDateRange.startDate}_to_${customDateRange.endDate}`
        : `Nam_${currentYear}`;

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `APEX_Review_${fileSuffix}.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) {
      console.error('Error exporting Review to Excel:', e);
    }
  }, [reviewData, currentWeek, currentYear, weekDates, timeRange, today, selectedWeeks, customDateRange, getProjectColor]);

  useImperativeHandle(ref, () => ({
    exportExcel: handleExportExcel
  }), [handleExportExcel]);

  return (
    <div className="personal-table-wrapper">
      <div className="max-h-[calc(100vh-335px)] overflow-y-auto overflow-x-auto custom-scrollbar">
        <table className="w-full border-collapse table-fixed" style={{ minWidth: '1360px' }}>
          <colgroup>
            <col style={{ width: '130px' }} />
            <col style={{ width: '150px' }} />
            <col style={{ width: '160px' }} />
            <col style={{ width: '150px' }} />
            <col style={{ width: '280px' }} />
            <col style={{ width: '110px' }} />
            <col style={{ width: '110px' }} />
            <col style={{ width: '115px' }} />
            <col style={{ width: '100px' }} />
            <col style={{ width: '160px' }} />
          </colgroup>
          <thead>
            <tr className="bg-[var(--bg-card)]">
              <th className="th-primary sticky z-[35] text-left border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>TEAM</th>
              <th className="th-primary sticky z-[35] text-left border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>PROJECT CODE</th>
              <th className="th-primary sticky z-[35] text-left border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>USER</th>
              <th className="th-primary sticky z-[35] text-left border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>TASK TYPE</th>
              <th className="th-primary sticky z-[35] text-left border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>TASK NAME</th>
              <th className="th-primary sticky z-[35] text-center border-b border-r border-[var(--border)] text-emerald-600 dark:text-emerald-400" style={{ top: '0px', paddingLeft: '8px', paddingRight: '8px' }}>PLAN TIME</th>
              <th className="th-primary sticky z-[35] text-center border-b border-r border-[var(--border)] text-sky-600 dark:text-sky-400" style={{ top: '0px', paddingLeft: '8px', paddingRight: '8px' }}>USER TIME</th>
              <th className="th-primary sticky z-[35] text-center border-b border-r border-[var(--border)] text-indigo-600 dark:text-indigo-400" style={{ top: '0px', paddingLeft: '8px', paddingRight: '8px' }}>TIME SHEET</th>
              <th className="th-primary sticky z-[35] text-center border-b border-r border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '8px', paddingRight: '8px' }}>POINT</th>
              <th className="th-primary sticky z-[35] text-center border-b border-[var(--border)] text-[var(--text-main)] dark:text-white" style={{ top: '0px', paddingLeft: '12px', paddingRight: '12px' }}>REVIEW</th>
            </tr>
          </thead>
          <tbody>
            {!reviewData.teams || reviewData.teams.length === 0 ? (
              <tr>
                <td colSpan={10} className="text-center py-[50px]">
                  <CalendarDays size={32} className="text-[var(--text-muted)] opacity-30 mx-auto mb-2" />
                  <p className="text-[13px] font-bold text-[var(--text-muted)] uppercase tracking-[0.15em]">
                    No review tasks found for this period
                  </p>
                </td>
              </tr>
            ) : (
              reviewData.teams.map((team, ti) => (
                <React.Fragment key={team.name || ti}>
                  {team.users.map((u, ui) =>
                    u.projects.map((project, pi) =>
                      project.taskTypes.map((tt, tti) =>
                        tt.tasks.map((task, ki) => {
                          const isEvenRow = ki % 2 === 0;
                          const rowBg = isEvenRow ? 'bg-[var(--bg-surface)]/30' : 'bg-transparent';

                          return (
                            <tr
                              key={`${ti}-${ui}-${pi}-${tti}-${task.id || ki}`}
                              className={`hover:bg-indigo-500/10 transition-colors border-b border-[var(--border)] ${rowBg}`}
                            >
                              {/* 1. TEAM */}
                              {ui === 0 && pi === 0 && tti === 0 && ki === 0 && (
                                <td
                                  rowSpan={team.totalRows}
                                  className="py-[10px] text-[13px] leading-[20px] font-bold text-indigo-500 uppercase tracking-normal border-r border-[var(--border)] bg-indigo-500/[0.04] align-middle"
                                  style={{ paddingLeft: '12px', paddingRight: '12px' }}
                                >
                                  {team.name}
                                </td>
                              )}

                              {/* 2. PROJECT CODE */}
                              {tti === 0 && ki === 0 && (
                                <td
                                  rowSpan={project.totalRows}
                                  className="py-[10px] text-[13px] leading-[20px] font-bold border-r border-[var(--border)] uppercase bg-[var(--bg-surface)]/10 align-middle"
                                  style={{
                                    color: project.name === 'APEX ANNUAL LEAVE'
                                      ? '#f59e0b'
                                      : project.name === 'APEX FREE'
                                      ? '#06b6d4'
                                      : getProjectColor?.(project.name),
                                    paddingLeft: '12px',
                                    paddingRight: '12px'
                                  }}
                                  title={project.fullName}
                                >
                                  <div className="line-clamp-1 tracking-normal" title={project.fullName}>
                                    {project.name}
                                  </div>
                                </td>
                              )}

                              {/* 3. USER (Grouped across all projects) */}
                              {pi === 0 && tti === 0 && ki === 0 && (
                                <td
                                  rowSpan={u.totalRows}
                                  className="py-[10px] text-[13px] leading-[20px] text-[var(--c-cyan)] font-semibold border-r border-[var(--border)] align-middle"
                                  style={{ paddingLeft: '12px', paddingRight: '12px' }}
                                >
                                  <div className="line-clamp-1" title={u.userName}>
                                    {u.userName}
                                  </div>
                                </td>
                              )}

                              {/* 4. TASK TYPE (Grouped) */}
                              {ki === 0 && (
                                <td
                                  rowSpan={tt.rowSpan}
                                  className="py-[10px] text-[13px] leading-[20px] border-r border-[var(--border)] align-middle"
                                  style={{ paddingLeft: '12px', paddingRight: '12px' }}
                                >
                                  <span className={`font-bold tracking-normal uppercase whitespace-normal break-words ${getTaskTypeTextStyle(tt.taskType)}`} title={tt.taskType}>
                                    {tt.taskType}
                                  </span>
                                </td>
                              )}

                              {/* 5. TASK NAME */}
                              <td
                                className="py-[10px] text-[13px] leading-[20px] text-[var(--text-main)] font-medium border-r border-[var(--border)] align-middle"
                                style={{ paddingLeft: '12px', paddingRight: '12px' }}
                              >
                                <div className="line-clamp-1" title={task.taskName}>
                                  {task.taskName}
                                </div>
                              </td>

                              {/* 6. PLAN TIME */}
                              <td className="text-center py-[10px] text-[13px] leading-[20px] font-mono border-r border-[var(--border)] align-middle font-semibold text-emerald-600 dark:text-emerald-400">
                                {task.planHours > 0 ? `${task.planHours.toFixed(2)}h` : '-'}
                              </td>

                              {/* 7. USER TIME */}
                              <td className="text-center py-[10px] text-[13px] leading-[20px] font-mono border-r border-[var(--border)] align-middle font-semibold text-sky-600 dark:text-sky-400">
                                {task.userHours > 0 ? `${task.userHours.toFixed(2)}h` : '-'}
                              </td>

                              {/* 8. TIME SHEET (Per Task Type if timesheet-only APEX, otherwise per User + Project) */}
                              {!project.hasTaskRows ? (
                                ki === 0 && (
                                  <td
                                    rowSpan={tt.rowSpan}
                                    className="text-center py-[10px] text-[13px] leading-[20px] font-mono border-r border-[var(--border)] align-middle font-bold text-indigo-600 dark:text-indigo-400"
                                  >
                                    {tt.timesheetHours > 0 ? `${tt.timesheetHours.toFixed(2)}h` : '-'}
                                  </td>
                                )
                              ) : (
                                tti === 0 && ki === 0 && (
                                  <td
                                    rowSpan={project.totalRows}
                                    className="text-center py-[10px] text-[13px] leading-[20px] font-mono border-r border-[var(--border)] align-middle font-bold text-indigo-600 dark:text-indigo-400"
                                  >
                                    {project.timesheetHours > 0 ? `${project.timesheetHours.toFixed(2)}h` : '-'}
                                  </td>
                                )
                              )}

                              {/* 9. POINT (Empty) */}
                              <td className="text-center py-[10px] text-[13px] leading-[20px] border-r border-[var(--border)] align-middle" />

                              {/* 10. REVIEW (Empty) */}
                              <td className="py-[10px] text-[13px] leading-[20px] align-middle" style={{ paddingLeft: '12px', paddingRight: '12px' }} />
                            </tr>
                          );
                        })
                      )
                    )
                  )}
                </React.Fragment>
              ))
            )}
          </tbody>
          {reviewData.teams && reviewData.teams.length > 0 && (
            <tfoot>
              <tr className="bg-[var(--bg-card)] border-t-2 border-[var(--border)] font-black text-[13px] sticky bottom-0 z-20">
                <td colSpan={5} className="py-[12px] text-right uppercase tracking-wider text-[var(--text-main)] dark:text-white border-r border-[var(--border)]" style={{ paddingRight: '16px' }}>
                  TOTAL
                </td>
                <td className="py-[12px] text-center font-mono text-emerald-600 dark:text-emerald-400 border-r border-[var(--border)]">
                  {reviewData.totalPlanHours.toFixed(2)}h
                </td>
                <td className="py-[12px] text-center font-mono text-sky-600 dark:text-sky-400 border-r border-[var(--border)]">
                  {reviewData.totalUserHours.toFixed(2)}h
                </td>
                <td className="py-[12px] text-center font-mono text-indigo-600 dark:text-indigo-400 border-r border-[var(--border)]">
                  {reviewData.totalTimesheetHours.toFixed(2)}h
                </td>
                <td className="py-[12px] text-center border-r border-[var(--border)]" />
                <td className="py-[12px]" />
              </tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
});

ReviewView.displayName = 'ReviewView';

export default ReviewView;
