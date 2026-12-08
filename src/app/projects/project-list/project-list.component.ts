
import { AfterViewInit, Component, OnInit, ViewChild } from '@angular/core';
import { FormControl } from '@angular/forms';
import { Router } from '@angular/router';
import { MatPaginator } from '@angular/material/paginator';
import { MatTableDataSource } from '@angular/material/table';
import { MatSort } from '@angular/material/sort';
import { MatDialog } from '@angular/material/dialog';

import { ProjectService } from '../project.service';
import { AddEditProjectComponent } from '../add-edit-project/add-edit-project.component';
import { ConfirmDialogComponent } from 'src/app/shared/confirm-dialog/confirm-dialog.component';
import { CommonService } from 'src/app/core/common.service';
import { NotificationService } from 'src/app/notification/notification.service';

@Component({
  selector: 'app-projects',
  templateUrl: './project-list.component.html',
  styleUrls: ['./project-list.component.scss']
})
export class ProjectListComponent implements OnInit, AfterViewInit {

  // Synthetic benchmark configuration
  private readonly USE_SYNTHETIC_EXPORT_DATA = true;
  private readonly TEST_DATA_SIZE = 50000;

  private exportWorker: Worker | null=null;

  isWorkerExporting = false;
  workerExportProgress =0;
  workerExportStatus ='';
  workerCancelRequested =false;

  isExporting = false;
  exportProgress = 0;
  exportStatus = 'Preparing export...';

  projectData!: any;
  dataSource = new MatTableDataSource<any>([]);
  searchControl = new FormControl('');

  displayedColumns = [
    'name',
    'status',
    'startDate',
    'endDate',
    'assignedUsers',
    'description',
    'actions'
  ];

  columnLabel: any = {
    name: 'Project Name',
    status: 'Status',
    startDate: 'Start Date',
    endDate: 'End Date',
    assignedUsers: 'Assigned Users',
    description: 'Description',
    actions: 'Actions'
  };

  filterEmpty: any[] = [];

  @ViewChild(MatPaginator) paginator!: MatPaginator;
  @ViewChild(MatSort) sort!: MatSort;

  constructor(
    private projectService: ProjectService,
    private dialog: MatDialog,
    private router: Router,
    private commonService: CommonService,
    private notificationService: NotificationService
  ) {}

  // Generate synthetic projects for performance benchmarking
  private getExportProjects(): any[] {
    if (!this.USE_SYNTHETIC_EXPORT_DATA) {
      return this.dataSource.filteredData;
    }

    const statuses = [
      'In Progress',
      'Completed',
      'Pending'
    ];

    const users = [
      'Rahul Sharma',
      'Amit Verma',
      'Neha Patel',
      'Priya Singh',
      'Karan Mehta',
      'Sneha Gupta',
      'Vikram Joshi',
      'Ananya Rao',
      'Rohit Kumar',
      'Pooja Shah'
    ];

    return Array.from(
      { length: this.TEST_DATA_SIZE },
      (_, index) => ({
        id: index + 1,
        name: `Test Project ${index + 1}`,
        status: statuses[index % statuses.length],
        startDate: '2026-01-01',
        endDate: '2026-12-31',
        assignedUsers: users[index % users.length],
        description: `Synthetic project description for project ${index + 1}.`
      })
    );
  }

  // Log export performance
  private logExportPerformance(
    approach: string,
    datasetSize: number,
    startTime: number
  ): void {
    const executionTime = performance.now() - startTime;

    console.log('========== EXPORT PERFORMANCE ==========');
    console.log('Approach:', approach);
    console.log('Dataset Size:', datasetSize, 'projects');
    console.log('Execution Time:', executionTime.toFixed(2), 'ms');
    console.log('=========================================');
  }

  ngOnInit(): void {
    this.getProjectList();
  }

  ngAfterViewInit(): void {
    this.dataSource.paginator = this.paginator;
    this.dataSource.sort = this.sort;
  }

  // Fetch project list
  getProjectList(): void {
    this.projectService.getProjectListData().subscribe({
      next: (res: any) => {
        const projects = (Array.isArray(res) ? res : []).map(
          (element: any) => ({
            ...element,
            assignedUsers: Array.isArray(element.assignedUsers)
              ? element.assignedUsers.map((x: any) => x.name).join(', ')
              : element.assignedUsers || ''
          })
        );

        this.dataSource.data = projects;
        this.filterEmpty = [...projects];
      },
      error: (err: any) => {
        console.error('Error fetching projects:', err);
      }
    });
  }

  // Apply project filters
  applyFilters(value: any): void {
    const nullChecker = Object.values(value).every(
      x => x === '' || x === null || x === undefined
    );

    if (nullChecker) {
      this.dataSource.data = [...this.filterEmpty];
      return;
    }

    const { name, status, fromDate, toDate } = value;
    let filterData = [...this.filterEmpty];

    if (name) {
      filterData = filterData.filter((x: any) =>
        (x.name || '').toLowerCase().includes(name.toLowerCase())
      );
    }

    if (status && status !== 'All') {
      filterData = filterData.filter(
        (x: any) => x.status === status
      );
    }

    if (fromDate || toDate) {
      const fromTime = fromDate
        ? new Date(fromDate).getTime()
        : null;

      const toTime = toDate
        ? new Date(toDate).getTime()
        : null;

      filterData = filterData.filter((item: any) => {
        const itemStart = new Date(item.startDate).getTime();
        const itemEnd = new Date(item.endDate).getTime();

        if (fromTime !== null && toTime !== null) {
          return itemStart >= fromTime && itemEnd <= toTime;
        }

        if (fromTime !== null) {
          return itemStart >= fromTime;
        }

        if (toTime !== null) {
          return itemEnd <= toTime;
        }

        return true;
      });
    }

    this.dataSource.data = filterData;

    if (this.paginator) {
      this.paginator.firstPage();
    }
  }

  // Export projects to Excel using the main thread
  async exportToExcel(): Promise<void> {
    const projects = this.getExportProjects();
    const startTime = performance.now();

    if (!projects.length) {
      this.commonService.getSnackBar({
        message: 'No projects available to export',
        button: 'Close',
        duration: 2000
      });
      return;
    }

    this.isExporting = true;
    this.exportProgress = 0;
    this.exportStatus = 'Preparing Excel export...';

    try {
      const ExcelJS = await import('exceljs');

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

      projects.forEach((project: any) => {
        worksheet.addRow({
          name: project.name ?? '',
          status: project.status ?? '',
          startDate: project.startDate ?? '',
          endDate: project.endDate ?? '',
          assignedUsers: project.assignedUsers ?? '',
          description: project.description ?? ''
        });
      });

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

      worksheet.eachRow((row) => {
        row.eachCell((cell) => {
          cell.border = {
            top: { style: 'thin' },
            left: { style: 'thin' },
            bottom: { style: 'thin' },
            right: { style: 'thin' }
          };
        });
      });

      worksheet.views = [
        { state: 'frozen', ySplit: 1 }
      ];

      worksheet.autoFilter = {
        from: 'A1',
        to: 'F1'
      };

      // Main-thread export does not provide genuine incremental progress
      this.exportProgress = 50;
      this.exportStatus = 'Generating Excel file...';

      const buffer = await workbook.xlsx.writeBuffer();

      this.exportProgress = 100;
      this.exportStatus = 'Export completed successfully';

      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });

      const url = window.URL.createObjectURL(blob);
      const link = document.createElement('a');

      link.href = url;
      link.download = 'EPMS_Projects_Export.xlsx';
      link.click();

      window.URL.revokeObjectURL(url);

      // Log actual main-thread export time
      this.logExportPerformance(
        'Main Thread',
        projects.length,
        startTime
      );

    } catch (error) {
      console.error('Excel export failed:', error);

      this.commonService.getSnackBar({
        message: 'Unable to export projects to Excel',
        button: 'Close',
        duration: 2000
      });

    } finally {
      setTimeout(() => {
        this.isExporting = false;
        this.exportProgress = 0;
      }, 1500);
    }
  }

  exportUsingWorker(){
    if(this.isExporting || this.isWorkerExporting){
      return;
    }

    const projects = this.getExportProjects();

    if(!projects.length){
      console.warn('No projects available to export');
      return;
    }
    this.workerCancelRequested =false;

    const startTime = performance.now();

    this.isWorkerExporting = true;
    this.workerExportProgress =0;
    this.workerExportStatus = 'Starting export...'

    this.exportWorker = new Worker (
      new URL('./excel-export.worker',import.meta.url)
    )

    this.exportWorker.onmessage = ({data}) =>{
      if(data.type === 'PROGRESS'){
        if(!this.workerCancelRequested){
          this.workerExportProgress = data.progress;;
          this.workerExportStatus = data.status;
        }
        return;
      }

      if(data.type === 'SUCCESS' && !this.workerCancelRequested){
        const blob = new Blob([data.buffer], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        })

        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');

        link.href = url;
        link.download = 'EPMS_Projects_WebWorker_Export.xlsx';
        link.click()

        setTimeout(() => URL.revokeObjectURL(url), 1000);

        this.logExportPerformance(
          'Web Worker',
          projects.length,
          startTime
        )
      }
      else if(data.type === 'CANCELED'){
        console.log('Excel export. Cancelled');
      }
      else if(data.type ==='ERROR'){
        console.error('Excel export failed:', data);
      }

      this.finishWorkerExport();
    }
    this.exportWorker.postMessage({
      type:'EXPORT',
      projects
    })

  }

  cancelWorkerExport() {
    if(!this.exportWorker || !this.isWorkerExporting){
      return;
    }
    this.workerCancelRequested=true;
    this,this.workerExportStatus = 'Cancelling export...'

    this.exportWorker.postMessage({
      type:'CANCEL'
    })
  }

  private finishWorkerExport() {
    this.exportWorker?.terminate();
    this.exportWorker = null;

    this.isWorkerExporting = false;
    this.workerExportProgress =0;
    this.workerExportStatus = '';
    this.workerCancelRequested =false;
  }

  // Add project
  addProject(): void {
    const dialogRef = this.dialog.open(AddEditProjectComponent, {
      width: '800px',
      data: { mode: 'Add' }
    });

    dialogRef.afterClosed().subscribe((result) => {
      if (result) {
        const data = {
          message: 'You have successfully Added Project',
          button: 'Close',
          duration: 2000
        };

        this.notificationService.addNotification({
          message: 'new project added',
          type: 'info',
          timestamp: new Date()
        });

        this.commonService.getSnackBar(data);
        this.getProjectList();
      }
    });
  }

  // Edit project
  editProject(id: string): void {
    const dialogRef = this.dialog.open(AddEditProjectComponent, {
      width: '800px',
      data: { mode: 'Edit', id: id }
    });

    dialogRef.afterClosed().subscribe((result) => {
      if (result) {
        const data = {
          message: 'You have successfully Updated Project',
          button: 'Close',
          duration: 2000
        };

        this.notificationService.addNotification({
          message: '1 project updated',
          type: 'info',
          timestamp: new Date()
        });

        this.commonService.getSnackBar(data);
        this.getProjectList();
      }
    });
  }

  // Delete project
  deleteProject(id: string): void {
    this.dialog.open(ConfirmDialogComponent, {
      data: {
        title: 'Delete Project',
        message: 'Are you sure you want to delete this project?'
      }
    }).afterClosed().subscribe((result) => {
      if (result) {
        this.projectService.deleteProjects(id).subscribe(() => {
          const data = {
            message: 'You have successfully Deleted Project',
            button: 'Close',
            duration: 2000
          };

          this.notificationService.addNotification({
            message: '1 project deleted',
            button: 'Close',
            duration: 2000
          });

          this.notificationService.addNotification({
            message: '1 project deleted',
            type: 'warning',
            timestamp: new Date()
          });

          this.commonService.getSnackBar(data);
          this.getProjectList();
        });
      }
    });
  }

  // Track table rows
  trackByProjectId(index: number, project: any): any {
    return project.id;
  }

  // Navigate to project tasks
  viewtasks(id: string): void {
    this.router.navigate(['/projects', id, 'tasks']);
  }
}
