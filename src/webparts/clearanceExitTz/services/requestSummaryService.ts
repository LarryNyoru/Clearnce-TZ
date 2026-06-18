import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/items';

import type { IRequest } from './requestsService';
import {
  REQUEST_SUMMARY_LIBRARY_NAME,
  REQUEST_SUMMARY_PDF_SECTIONS,
  REQUEST_SUMMARY_EXTRA_FIELDS,
  buildRequestSummaryFileName,
  formatRequestSummaryValue,
  getEmployeeSummaryEmail,
} from './requestSummaryShared';
import { getSP } from './spConfig';
import { generateRequestSummaryPdfBlob } from '../components/HRAdvisors/RequestSummaryPdf';

export const generateRequestSummaryPdf = async (request: IRequest): Promise<Blob> =>
  generateRequestSummaryPdfBlob(
    request,
    REQUEST_SUMMARY_PDF_SECTIONS,
    REQUEST_SUMMARY_EXTRA_FIELDS,
    formatRequestSummaryValue
  );

export const uploadRequestSummaryPdf = async (request: IRequest, pdfBlob: Blob): Promise<void> => {
  const sp = getSP();
  const fileName = buildRequestSummaryFileName(request);
  const employeeName = (request.Title || '').trim();
  const employeeEmail = getEmployeeSummaryEmail(request);
  const requestStatus = (request.Status || 'Approved').trim();

  const uploadResult = await sp.web.lists
    .getByTitle(REQUEST_SUMMARY_LIBRARY_NAME)
    .rootFolder.files.addUsingPath(fileName, pdfBlob, { Overwrite: true });

  const item = await sp.web.getFileByServerRelativePath(uploadResult.ServerRelativeUrl).getItem();
  await item.update({
    Title: fileName,
    // Description: `Clearance exit summary for ${employeeName || 'employee'} (Request #${request.Id})`,
    Employee_x0020_Name: employeeName,
    Employee_x0020_Email: employeeEmail,
    Request_x0020_Status: requestStatus,
  });
};

export const generateAndUploadRequestSummaryPdf = async (request: IRequest): Promise<void> => {
  const pdfBlob = await generateRequestSummaryPdf(request);
  await uploadRequestSummaryPdf(request, pdfBlob);
};
