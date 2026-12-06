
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

addEventListener(
  'message',
  async ({ data }: MessageEvent<WorkerRequest>) => {

    // Handle cancellation request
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

      worksheet.columns = [
        { header: 'Project Name', key: 'name', width: 25 },
        { header: 'Status', key: 'status', width: 18 },
        { header: 'Start Date', key: 'startDate', width: 18 },
        { header: 'End Date', key: 'endDate', width: 18 },
        { header: 'Assigned Users', key: 'assignedUsers', width: 30 },
        { header: 'Description', key: 'description', width: 40 }
      ];

      const batchSize = 500;
      const totalProjects = projects.length;

      // Process projects in batches
      for (let start = 0; start < totalProjects; start += batchSize) {

        if (cancelled) {
          postMessage({ type: 'CANCELLED' });
          return;
        }

        const end = Math.min(start + batchSize, totalProjects);

        for (let index = start; index < end; index++) {
          const project = projects[index];

          worksheet.addRow({
            name: project.name ?? '',
            status: project.status ?? '',
            startDate: project.startDate ?? '',
            endDate: project.endDate ?? '',
            assignedUsers: project.assignedUsers ?? '',
            description: project.description ?? ''
          });
        }

        const processed = end;

        const progress = Math.round(
          (processed / totalProjects) * 90
        );

        postMessage({
          type: 'PROGRESS',
          progress,
          status: `Processing ${processed} of ${totalProjects} projects`
        });

        // Yield so the worker can receive cancellation messages
        await new Promise<void>(resolve => setTimeout(resolve, 0));
      }

      if (cancelled) {
        postMessage({ type: 'CANCELLED' });
        return;
      }

      // Format header row
      const headerRow = worksheet.getRow(1);

      headerRow.font = {
        bold: true,
        color: { argb: 'FFFFFFFF' }
      };

      headerRow.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF4472C4' }
      };

      headerRow.alignment = {
        vertical: 'middle',
        horizontal: 'center'
      };

      // Apply cell borders
      worksheet.eachRow(row => {
        row.eachCell(cell => {
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
          };
        });
      });

      // Freeze header row
      worksheet.views = [
        {
          state: 'frozen',
          ySplit: 1
        }
      ];

      // Enable filters
      worksheet.autoFilter = {
        from: 'A1',
        to: `F${totalProjects + 1}`
      };

      // Check cancellation before serialization
      if (cancelled) {
        postMessage({ type: 'CANCELLED' });
        return;
      }

      postMessage({
        type: 'PROGRESS',
        progress: 95,
        status: 'Generating Excel file...'
      });

      // Generate Excel file
      const buffer = await workbook.xlsx.writeBuffer();

      // Serialization cannot be interrupted, but download can be prevented
      if (cancelled) {
        postMessage({ type: 'CANCELLED' });
        return;
      }

      const arrayBuffer = new Uint8Array(buffer).slice().buffer as ArrayBuffer;

      // Transfer buffer to main thread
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
        message:
          error instanceof Error
            ? error.message
            : 'Excel export failed.'
      });
    }
  }
);
