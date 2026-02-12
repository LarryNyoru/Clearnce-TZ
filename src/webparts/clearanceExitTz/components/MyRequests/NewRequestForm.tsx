import {
  makeStyles,
  tokens,
  Input,
  Textarea,
  Button,
  Field,
  Divider,
  Text,
  Spinner,
} from '@fluentui/react-components';
import { DismissRegular, ChevronRightRegular, CheckmarkCircleRegular } from '@fluentui/react-icons';

import { useFormik } from 'formik';
import * as React from 'react';
import * as Yup from 'yup';

import {
  getBusinessUnits,
  getDepartments,
  getApprovers,
  createRequest,
  IBusinessUnit,
  IDepartment,
  IApprover,
} from '../../services';

const useStyles = makeStyles({
  form: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalL,
  },
  section: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalM,
  },
  sectionTitle: {
    fontSize: tokens.fontSizeBase400,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    marginBottom: tokens.spacingVerticalS,
  },
  formGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: tokens.spacingHorizontalXL,
    '@media (max-width: 768px)': {
      gridTemplateColumns: '1fr',
    },
  },
  readOnlyField: {
    backgroundColor: tokens.colorNeutralBackground3,
  },
  buttonRow: {
    display: 'flex',
    gap: tokens.spacingHorizontalM,
    justifyContent: 'flex-start',
    marginTop: tokens.spacingVerticalL,
  },
  // Native select styling
  selectWrapper: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalXS,
  },
  label: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightRegular,
    color: tokens.colorNeutralForeground1,
  },
  requiredStar: {
    color: tokens.colorPaletteRedForeground1,
    marginLeft: '4px',
  },
  select: {
    width: '100%',
    height: '32px',
    padding: '0 8px',
    fontSize: tokens.fontSizeBase300,
    fontFamily: 'inherit',
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    outline: 'none',
    appearance: 'none',
    backgroundImage: `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'%3E%3Cpath fill='%23605e5c' d='M2.5 4.5L6 8l3.5-3.5z'/%3E%3C/svg%3E")`,
    backgroundRepeat: 'no-repeat',
    backgroundPosition: 'right 8px center',
    paddingRight: '28px',
  },
  selectReadOnly: {
    backgroundColor: tokens.colorNeutralBackground3,
    cursor: 'default',
    pointerEvents: 'none' as const,
  },
  selectError: {
    border: `1px solid ${tokens.colorPaletteRedBorder1}`,
  },
  errorMessage: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorPaletteRedForeground1,
    marginTop: tokens.spacingVerticalXS,
  },
});

// Form values interface
export interface IClearanceFormValues {
  // Employee Details
  name: string;
  personalEmail: string;
  businessUnit: string;
  businessUnitId: number | undefined; // Lookup ID for SharePoint
  companyNo: string;
  department: string;
  departmentId: number | undefined; // Lookup ID for SharePoint
  mobileNumber: string;
  country: string;
  // Request Details
  dateOfExit: string;
  remarks: string;
  // Approvers Details (storing approver names)
  lineManagerApprover: string;
  staffShopApprover: string;
  saccoApprover: string;
  facilitiesApprover: string;
  clinicApprover: string;
  teApprover: string;
  financeApprover: string;
  securityApprover: string;
  hrBusinessPartnerApprover: string;
  dbsApprover: string;
}

// Default empty values
export const defaultFormValues: IClearanceFormValues = {
  name: '',
  personalEmail: '',
  businessUnit: '',
  businessUnitId: undefined,
  companyNo: '',
  department: '',
  departmentId: undefined,
  mobileNumber: '',
  country: 'KENYA',
  dateOfExit: '',
  remarks: '',
  lineManagerApprover: '',
  staffShopApprover: '',
  saccoApprover: '',
  facilitiesApprover: '',
  clinicApprover: '',
  teApprover: '',
  financeApprover: '',
  securityApprover: '',
  hrBusinessPartnerApprover: '',
  dbsApprover: '',
};

// Validation schema using Yup
const validationSchema = Yup.object().shape({
  // Employee Details
  name: Yup.string().required('Name is required').min(2, 'Name must be at least 2 characters'),
  personalEmail: Yup.string()
    .required('Personal email is required')
    .email('Please enter a valid email address'),
  businessUnit: Yup.string().required('Business unit is required'),
  companyNo: Yup.string(),
  department: Yup.string().required('Department is required'),
  mobileNumber: Yup.string()
    .required('Mobile number is required')
    .matches(/^[+]?[\d\s-]+$/, 'Please enter a valid phone number'),
  country: Yup.string(),
  // Request Details
  dateOfExit: Yup.date()
    .required('Date of exit is required')
    .min(new Date(), 'Date of exit must be in the future'),
  remarks: Yup.string().max(500, 'Remarks cannot exceed 500 characters'),
  // Approvers Details
  lineManagerApprover: Yup.string().required('Line manager approver is required'),
  staffShopApprover: Yup.string(),
  saccoApprover: Yup.string(),
  facilitiesApprover: Yup.string(),
  clinicApprover: Yup.string(),
  teApprover: Yup.string(),
  financeApprover: Yup.string(),
  securityApprover: Yup.string(),
  hrBusinessPartnerApprover: Yup.string(),
  dbsApprover: Yup.string(),
});

export type FormMode = 'create' | 'view';

export interface INewRequestFormProps {
  /** Form mode - 'create' for new request, 'view' for viewing existing */
  mode?: FormMode;
  /** Initial values to pre-fill the form (used in view mode or for editing) */
  initialData?: Partial<IClearanceFormValues>;
  /** Callback when form is submitted successfully */
  onSubmit?: (values: IClearanceFormValues) => void;
  /** Callback when cancel/close is clicked */
  onCancel?: () => void;
}

// Custom Select component
interface ISelectFieldProps {
  label: string;
  name: string;
  value: string;
  options: Array<{ value: string; label: string }>;
  onChange: (value: string) => void;
  onBlur?: () => void;
  placeholder?: string;
  required?: boolean;
  readOnly?: boolean;
  error?: string;
  touched?: boolean;
}

const SelectField: React.FC<ISelectFieldProps> = ({
  label,
  name,
  value,
  options,
  onChange,
  onBlur,
  placeholder = 'Select an option',
  required = false,
  readOnly = false,
  error,
  touched,
}) => {
  const styles = useStyles();
  const showError = touched && error;

  return (
    <div className={styles.selectWrapper}>
      <label htmlFor={name} className={styles.label}>
        {label}
        {required && <span className={styles.requiredStar}>*</span>}
      </label>
      <select
        id={name}
        name={name}
        value={value}
        onChange={e => onChange(e.target.value)}
        onBlur={onBlur}
        disabled={readOnly}
        className={`${styles.select} ${readOnly ? styles.selectReadOnly : ''} ${showError ? styles.selectError : ''}`}
      >
        <option value="">{placeholder}</option>
        {options.map(opt => (
          <option key={opt.value} value={opt.value}>
            {opt.label}
          </option>
        ))}
      </select>
      {showError && <span className={styles.errorMessage}>{error}</span>}
    </div>
  );
};

export const NewRequestForm: React.FC<INewRequestFormProps> = ({
  mode = 'create',
  initialData,
  onSubmit,
  onCancel,
}) => {
  const styles = useStyles();
  const isViewMode = mode === 'view';

  // State for dropdown data from SharePoint
  const [businessUnits, setBusinessUnits] = React.useState<IBusinessUnit[]>([]);
  const [departments, setDepartments] = React.useState<IDepartment[]>([]);
  const [approvers, setApprovers] = React.useState<IApprover[]>([]);
  const [isLoadingData, setIsLoadingData] = React.useState(true);
  const [loadError, setLoadError] = React.useState<string | null>(null);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [submitSuccess, setSubmitSuccess] = React.useState(false);

  // Fetch dropdown data from SharePoint on mount
  React.useEffect(() => {
    const fetchDropdownData = async (): Promise<void> => {
      setIsLoadingData(true);
      setLoadError(null);

      try {
        const [businessUnitsData, departmentsData, approversData] = await Promise.all([
          getBusinessUnits(),
          getDepartments(),
          getApprovers(),
        ]);

        setBusinessUnits(businessUnitsData);
        setDepartments(departmentsData);
        setApprovers(approversData);
      } catch (error) {
        console.error('Error fetching dropdown data:', error);
        setLoadError('Failed to load form data. Please try again.');
      } finally {
        setIsLoadingData(false);
      }
    };

    fetchDropdownData().catch(() => undefined);
  }, []);

  // Transform data for dropdown options
  const businessUnitOptions = businessUnits.map(bu => ({
    value: String(bu.Id),
    label: bu.Title,
  }));

  const departmentOptions = departments.map(dept => ({
    value: String(dept.Id),
    label: dept.Title,
  }));

  // Group approvers by role for the dropdowns
  const getApproversByRole = (roleName: string): Array<{ value: string; label: string }> => {
    return approvers
      .filter(approver => approver.Role?.Title === roleName)
      .map(approver => ({
        value: approver.Title, // Using name as the value to submit
        label: `${approver.Title} (${approver.Email})`,
      }));
  };

  // Merge default values with initial data
  const initialValues: IClearanceFormValues = {
    ...defaultFormValues,
    ...initialData,
  };

  // Formik hook
  const formik = useFormik<IClearanceFormValues>({
    initialValues,
    validationSchema: isViewMode ? undefined : validationSchema,
    enableReinitialize: true,
    onSubmit: async values => {
      if (!values.businessUnitId || !values.departmentId) {
        return;
      }

      setIsSubmitting(true);
      try {
        // Create the request payload matching SharePoint column names
        await createRequest({
          Title: values.name,
          Email: values.personalEmail,
          Business_x0020_UnitId: values.businessUnitId,
          Company_x0020_No: values.companyNo,
          DepartmentId: values.departmentId,
          Mobile_x0020_Number: values.mobileNumber,
          Country: values.country,
          Date: values.dateOfExit,
          Remarks: values.remarks,
          Line_x0020_Manager_x0020_Approve: values.lineManagerApprover,
          Staff_x0020_Shop_x0020_Approver: values.staffShopApprover,
          Sacco_x0020_Approver: values.saccoApprover,
          Facilities_x0020_Approver: values.facilitiesApprover,
          Clinic_x0020_Approver: values.clinicApprover,
          T_x0020__x0026__x0020_E_x0020_Ap: values.teApprover,
          Finance_x0020_Approver: values.financeApprover,
          Security_x0020_Approver: values.securityApprover,
          HR_x0020_Business_x0020_Partner_: values.hrBusinessPartnerApprover,
          DBS_x0020_Approver: values.dbsApprover,
          Status: 'Pending', // Initial status for new requests
        });

        console.log('Request created successfully');
        setSubmitSuccess(true);

        // Show success message for 2 seconds before closing
        setTimeout(() => {
          onSubmit?.(values);
        }, 2000);
      } catch (error) {
        console.error('Error creating request:', error);
        alert('Failed to submit request. Please try again.');
        setIsSubmitting(false);
      }
    },
  });

  // Helper to check if field has error and was touched
  const getFieldValidationState = (
    fieldName: keyof IClearanceFormValues
  ): 'error' | 'none' | 'success' => {
    if (isViewMode) return 'none';
    if (formik.touched[fieldName] && formik.errors[fieldName]) {
      return 'error';
    }
    if (formik.touched[fieldName] && !formik.errors[fieldName]) {
      return 'success';
    }
    return 'none';
  };

  // Helper to get error message
  const getFieldError = (fieldName: keyof IClearanceFormValues): string | undefined => {
    if (isViewMode) return undefined;
    return formik.touched[fieldName] ? (formik.errors[fieldName] as string) : undefined;
  };

  // Show loading spinner while fetching data
  if (isLoadingData) {
    return (
      <div style={{ display: 'flex', justifyContent: 'center', padding: '40px' }}>
        <Spinner label="Loading form data..." />
      </div>
    );
  }

  // Show error if data fetch failed
  if (loadError) {
    return (
      <div style={{ padding: '20px', color: tokens.colorPaletteRedForeground1 }}>
        <Text>{loadError}</Text>
        <Button onClick={() => window.location.reload()} style={{ marginTop: '10px' }}>
          Retry
        </Button>
      </div>
    );
  }

  // Show success message after submission
  if (submitSuccess) {
    return (
      <div
        style={{
          display: 'flex',
          flexDirection: 'column',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '60px 20px',
          textAlign: 'center',
          gap: tokens.spacingVerticalL,
        }}
      >
        <div
          style={{
            width: '80px',
            height: '80px',
            borderRadius: '50%',
            backgroundColor: tokens.colorPaletteGreenBackground2,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
          }}
        >
          <CheckmarkCircleRegular
            style={{ fontSize: '48px', color: tokens.colorPaletteGreenForeground1 }}
          />
        </div>
        <Text size={500} weight="semibold" style={{ color: tokens.colorPaletteGreenForeground1 }}>
          Request Submitted Successfully!
        </Text>
        <Text size={300} style={{ color: tokens.colorNeutralForeground2 }}>
          Your clearance request has been submitted and is now pending approval.
        </Text>
      </div>
    );
  }

  return (
    <form className={styles.form} onSubmit={formik.handleSubmit}>
      {/* Employee Details Section */}
      <div className={styles.section}>
        <Text className={styles.sectionTitle}>Employee Details</Text>
        <div className={styles.formGrid}>
          <Field
            label="Name"
            required={!isViewMode}
            validationState={getFieldValidationState('name')}
            validationMessage={getFieldError('name')}
          >
            <Input
              id="name"
              name="name"
              placeholder="Enter a name or email address..."
              value={formik.values.name}
              onChange={(e, data) => formik.setFieldValue('name', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="Personal Email Address"
            required={!isViewMode}
            validationState={getFieldValidationState('personalEmail')}
            validationMessage={getFieldError('personalEmail')}
          >
            <Input
              id="personalEmail"
              name="personalEmail"
              type="email"
              placeholder="Enter personal email address"
              value={formik.values.personalEmail}
              onChange={(e, data) => formik.setFieldValue('personalEmail', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <SelectField
            label="Business Unit"
            name="businessUnit"
            value={formik.values.businessUnitId ? String(formik.values.businessUnitId) : ''}
            options={businessUnitOptions}
            onChange={value => {
              const selectedBU = businessUnits.find(bu => String(bu.Id) === value);
              formik.setFieldValue('businessUnitId', selectedBU?.Id).catch(() => undefined);
              formik.setFieldValue('businessUnit', selectedBU?.Title || '').catch(() => undefined);
            }}
            onBlur={() => formik.setFieldTouched('businessUnit', true)}
            placeholder="Select business unit"
            required={!isViewMode}
            readOnly={isViewMode}
            error={formik.errors.businessUnit}
            touched={formik.touched.businessUnit}
          />

          <Field label="Company No">
            <Input
              id="companyNo"
              name="companyNo"
              placeholder="Enter company number"
              value={formik.values.companyNo}
              onChange={(e, data) => formik.setFieldValue('companyNo', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <SelectField
            label="Department"
            name="department"
            value={formik.values.departmentId ? String(formik.values.departmentId) : ''}
            options={departmentOptions}
            onChange={value => {
              const selectedDept = departments.find(dept => String(dept.Id) === value);
              formik.setFieldValue('departmentId', selectedDept?.Id).catch(() => undefined);
              formik.setFieldValue('department', selectedDept?.Title || '').catch(() => undefined);
            }}
            onBlur={() => formik.setFieldTouched('department', true)}
            placeholder="Select department"
            required={!isViewMode}
            readOnly={isViewMode}
            error={formik.errors.department}
            touched={formik.touched.department}
          />

          <Field
            label="Mobile number"
            required={!isViewMode}
            validationState={getFieldValidationState('mobileNumber')}
            validationMessage={getFieldError('mobileNumber')}
          >
            <Input
              id="mobileNumber"
              name="mobileNumber"
              type="tel"
              placeholder="Enter mobile number"
              value={formik.values.mobileNumber}
              onChange={(e, data) => formik.setFieldValue('mobileNumber', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field label="Country">
            <Input
              id="country"
              name="country"
              value={formik.values.country}
              readOnly
              className={styles.readOnlyField}
            />
          </Field>
        </div>
      </div>

      <Divider />

      {/* Request Details Section */}
      <div className={styles.section}>
        <Text className={styles.sectionTitle}>Request Details</Text>
        <div className={styles.formGrid}>
          <Field
            label="Date Of Exit"
            required={!isViewMode}
            validationState={getFieldValidationState('dateOfExit')}
            validationMessage={getFieldError('dateOfExit')}
          >
            <Input
              id="dateOfExit"
              name="dateOfExit"
              type="date"
              value={formik.values.dateOfExit}
              onChange={(e, data) => formik.setFieldValue('dateOfExit', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="Remarks"
            validationState={getFieldValidationState('remarks')}
            validationMessage={getFieldError('remarks')}
          >
            <Textarea
              id="remarks"
              name="remarks"
              placeholder="Enter any additional remarks..."
              value={formik.values.remarks}
              onChange={(e, data) => formik.setFieldValue('remarks', data.value)}
              onBlur={formik.handleBlur}
              rows={4}
              resize="vertical"
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>
        </div>
      </div>

      <Divider />

      {/* Approvers Details Section */}
      <div className={styles.section}>
        <Text className={styles.sectionTitle}>Approvers Details</Text>
        <div className={styles.formGrid}>
          <Field
            label="Line manager approver"
            required={!isViewMode}
            validationState={getFieldValidationState('lineManagerApprover')}
            validationMessage={getFieldError('lineManagerApprover')}
          >
            <Input
              id="lineManagerApprover"
              name="lineManagerApprover"
              placeholder="Enter a name or email address..."
              value={formik.values.lineManagerApprover}
              onChange={(e, data) => formik.setFieldValue('lineManagerApprover', data.value)}
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <SelectField
            label="Staff Shop Approver"
            name="staffShopApprover"
            value={formik.values.staffShopApprover}
            options={getApproversByRole('Staff Shop Approver')}
            onChange={value => formik.setFieldValue('staffShopApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Sacco Approver"
            name="saccoApprover"
            value={formik.values.saccoApprover}
            options={getApproversByRole('Sacco Approver')}
            onChange={value => formik.setFieldValue('saccoApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Facilities Approver"
            name="facilitiesApprover"
            value={formik.values.facilitiesApprover}
            options={getApproversByRole('Facilities Approver')}
            onChange={value => formik.setFieldValue('facilitiesApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Clinic Approver"
            name="clinicApprover"
            value={formik.values.clinicApprover}
            options={getApproversByRole('Clinic Approver')}
            onChange={value => formik.setFieldValue('clinicApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="T & E Approver"
            name="teApprover"
            value={formik.values.teApprover}
            options={getApproversByRole('T & E Approver')}
            onChange={value => formik.setFieldValue('teApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Finance Approver"
            name="financeApprover"
            value={formik.values.financeApprover}
            options={getApproversByRole('Finance Approver')}
            onChange={value => formik.setFieldValue('financeApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Security Approver"
            name="securityApprover"
            value={formik.values.securityApprover}
            options={getApproversByRole('Security Approver')}
            onChange={value => formik.setFieldValue('securityApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="HR Business Partner Approver"
            name="hrBusinessPartnerApprover"
            value={formik.values.hrBusinessPartnerApprover}
            options={getApproversByRole('HR Business Partner Approver')}
            onChange={value => formik.setFieldValue('hrBusinessPartnerApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="DBS Approver"
            name="dbsApprover"
            value={formik.values.dbsApprover}
            options={getApproversByRole('DBS Approver')}
            onChange={value => formik.setFieldValue('dbsApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />
        </div>
      </div>

      {/* Action Buttons */}
      <div className={styles.buttonRow}>
        {isViewMode ? (
          <Button appearance="secondary" type="button" onClick={onCancel}>
            Close
          </Button>
        ) : (
          <>
            <Button
              appearance="primary"
              type="submit"
              icon={isSubmitting ? <Spinner size="tiny" /> : <ChevronRightRegular />}
              iconPosition="after"
              disabled={isSubmitting || formik.isSubmitting}
            >
              {isSubmitting ? 'Submitting...' : 'Submit'}
            </Button>
            <Button
              appearance="secondary"
              type="button"
              onClick={() => formik.resetForm()}
              icon={<DismissRegular />}
              disabled={isSubmitting}
            >
              Reset
            </Button>
          </>
        )}
      </div>
    </form>
  );
};
