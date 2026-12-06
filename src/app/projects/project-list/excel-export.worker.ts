
/// <reference lib="webworker" />

import * as ExcelJS from 'exceljs';

interface ExportRequest {
  type: 'EXPORT';
  projects: any[];
}

interface CancelRequest {
  type: 'CANCEL';
}

type WorkerRequest = ExportRequest | CancelRequest;

let cancelled = false;

addEventListener('message', async ({ data }: MessageEvent<WorkerRequest>) => {
  if (data.type === 'CANCEL') {
    cancelled = true;
    return;
  }

  if (data.type !== 'EXPORT') {
    return;
  }

  cancelled = false;

  try {
    const projects = data.projects;

    if (!projects || projects.length === 0) {
      postMessage({
        type: 'ERROR',
        message: 'No projects available for export.'
      });
      return;
    }

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Projects');

    // Configure Excel columns.
    worksheet.columns = [
      { header: 'Project Name', key: 'name', width: 25 },
      { header: 'Status', key: 'status', width: 18 },
      { header: 'Start Date', key: 'startDate', width: 18 },
      { header: 'End Date', key: 'endDate', width: 18 },
      { header: 'Assigned Users', key: 'assignedUsers', width: 30 },
      { header: 'Description', key: 'description', width: 40 }
    ];

    // Process projects in batches.
    const batchSize = 200;
    const totalProjects = projects.length;

    for (let start = 0; start < totalProjects; start += batchSize) {
      if (cancelled) {
        postMessage({ type: 'CANCELLED' });
        return;
      }

      const batch = projects.slice(start, start + batchSize);

      batch.forEach((project: any) => {
        worksheet.addRow({
          name: project.name ?? '',
          status: project.status ?? '',
          startDate: project.startDate ?? '',
          endDate: project.endDate ?? '',
          assignedUsers: project.assignedUsers ?? '',
          description: project.description ?? ''
        });
      });

      const processed = Math.min(
        start + batch.length,
        totalProjects
      );

      const progress = Math.round(
        (processed / totalProjects) * 90
      );

      postMessage({
        type: 'PROGRESS',
        progress,
        status: `Processing ${processed} of ${totalProjects} projects`
      });

      // Allow cancellation messages to be processed.
      await new Promise(resolve => setTimeout(resolve, 0));
    }

    if (cancelled) {
      postMessage({ type: 'CANCELLED' });
      return;
    }

    // Format the header row.
    const headerRow = worksheet.getRow(1);

    headerRow.font = {
      bold: true,
      size: 12
    };

    headerRow.alignment = {
      horizontal: 'center',
      vertical: 'middle'
    };

    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFD9EAF7' }
    };

    headerRow.height = 25;

    // Apply borders to worksheet cells.
    worksheet.eachRow(row => {
      row.eachCell(cell => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' }
        };
      });
    });

    // Freeze the header and enable filtering.
    worksheet.views = [
      { state: 'frozen', ySplit: 1 }
    ];

    worksheet.autoFilter = {
      from: 'A1',
      to: 'F1'
    };

    if (cancelled) {
      postMessage({ type: 'CANCELLED' });
      return;
    }

    postMessage({
      type: 'PROGRESS',
      progress: 95,
      status: 'Generating Excel file...'
    });

    // Generate the Excel file.
    const buffer = await workbook.xlsx.writeBuffer();

    if (cancelled) {
      postMessage({ type: 'CANCELLED' });
      return;
    }

    // Convert the result into a transferable ArrayBuffer.
    const arrayBuffer = new Uint8Array(buffer).slice().buffer;

    postMessage(
      {
        type: 'SUCCESS',
        buffer: arrayBuffer,
        fileName: 'EPMS_Projects_Export.xlsx'
      },
      [arrayBuffer]
    );

  } catch (error) {
    postMessage({
      type: 'ERROR',
      message: error instanceof Error
        ? error.message
        : 'Excel export failed.'
    });
  }
});
