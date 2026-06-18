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
  Radio,
  RadioGroup,
} from '@fluentui/react-components';
import {
  DismissRegular,
  ChevronRightRegular,
  CheckmarkCircleRegular,
  SearchRegular,
  DismissCircleRegular,
} from '@fluentui/react-icons';

import { useFormik } from 'formik';
import * as React from 'react';
import '@pnp/sp/site-users';

import {
  getBusinessUnits,
  getDepartments,
  getLocations,
  getLevels,
  getApprovers,
  createRequest,
  searchPeople,
} from '../../services';
import type {
  IBusinessUnit,
  IDepartment,
  ILocation,
  ILevel,
  IApprover,
  IPersonResult,
} from '../../services';

// Use require to avoid import-x parser issues with yup ESM entrypoint.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const Yup: typeof import('yup') = require('yup');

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
  // Radio group row
  radioRow: {
    display: 'flex',
    flexDirection: 'column' as const,
    gap: tokens.spacingVerticalXS,
    gridColumn: '1 / -1',
    padding: `${tokens.spacingVerticalS} 0`,
  },
  radioLabel: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  // People picker styles
  personPickerWrapper: {
    position: 'relative',
    width: '100%',
  },
  personPickerInputWrapper: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: '0 12px',
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    ':focus-within': {
      border: `2px solid ${tokens.colorBrandStroke1}`,
      padding: '0 11px',
    },
  },
  personPickerSearchIcon: {
    color: tokens.colorNeutralForeground3,
    fontSize: '18px',
    flexShrink: 0,
  },
  personPickerInput: {
    flex: 1,
    padding: '8px 0',
    fontSize: tokens.fontSizeBase300,
    fontFamily: tokens.fontFamilyBase,
    border: 'none',
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground1,
    outline: 'none',
    boxSizing: 'border-box' as const,
  },
  personPickerResults: {
    position: 'absolute',
    top: '100%',
    left: '0',
    right: '0',
    zIndex: 1000,
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow16,
    maxHeight: '240px',
    overflowY: 'auto' as const,
    marginTop: '4px',
  },
  personPickerItem: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    cursor: 'pointer',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  personPickerAvatar: {
    width: '36px',
    height: '36px',
    borderRadius: '50%',
    objectFit: 'cover' as const,
    flexShrink: 0,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  personPickerAvatarFallback: {
    width: '36px',
    height: '36px',
    borderRadius: '50%',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
  },
  personPickerItemInfo: {
    display: 'flex',
    flexDirection: 'column' as const,
    minWidth: 0,
    flex: 1,
  },
  personPickerItemName: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap' as const,
  },
  personPickerItemEmail: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap' as const,
  },
  personPickerSelected: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: '4px 8px 4px 4px',
    backgroundColor: tokens.colorNeutralBackground3,
    borderRadius: '16px',
    border: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  personPickerSelectedAvatar: {
    width: '28px',
    height: '28px',
    borderRadius: '50%',
    objectFit: 'cover' as const,
    flexShrink: 0,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  personPickerSelectedAvatarFallback: {
    width: '28px',
    height: '28px',
    borderRadius: '50%',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  personPickerSelectedInfo: {
    display: 'flex',
    flexDirection: 'column' as const,
  },
  personPickerSelectedName: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    lineHeight: '1.2',
  },
  personPickerSelectedEmail: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorNeutralForeground3,
    lineHeight: '1.2',
  },
  personPickerRemoveBtn: {
    color: tokens.colorNeutralForeground3,
    cursor: 'pointer',
    flexShrink: 0,
    fontSize: '18px',
    ':hover': {
      color: tokens.colorPaletteRedForeground1,
    },
  },
  personPickerNoResults: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: tokens.spacingHorizontalXS,
    padding: `${tokens.spacingVerticalM} ${tokens.spacingHorizontalM}`,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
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
  jobTitle: string;
  address: string;
  poBox: string;
  country: string;
  location: string;
  gender: string;
  level: string;
  // Request Details
  dateOfExit: string;
  reasonOfExit: string;
  otherReasonOfExit: string;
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
  jobTitle: '',
  address: '',
  poBox: '',
  country: '',
  location: '',
  gender: '',
  level: '',
  dateOfExit: '',
  reasonOfExit: '',
  otherReasonOfExit: '',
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

const getLocalTodayDateString = (): string => {
  const today = new Date();
  const offsetMs = today.getTimezoneOffset() * 60 * 1000;
  return new Date(today.getTime() - offsetMs).toISOString().split('T')[0];
};

const isTodayOrFutureDate = (value: Date | undefined): boolean => {
  if (!value) return false;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const selected = new Date(value);
  selected.setHours(0, 0, 0, 0);
  return selected >= today;
};

// Validation schema using Yup
const createValidationSchema = (isForSelf: boolean): ReturnType<typeof Yup.object> =>
  Yup.object().shape({
    // Employee Details
    name: Yup.string()
      .required('Employee name is required')
      .min(2, 'Name must be at least 2 characters'),
    personalEmail: Yup.string()
      .required('Personal email is required')
      .email('Please enter a valid email address'),
    businessUnit: Yup.string().required('Business unit is required'),
    companyNo: Yup.string(),
    department: Yup.string().required('Department is required'),
    mobileNumber: Yup.string()
      .required('Mobile number is required')
      .matches(/^[+]?[\d\s-]+$/, 'Please enter a valid phone number'),
    jobTitle: Yup.string(),
    address: Yup.string(),
    poBox: Yup.string(),
    country: Yup.string(),
    location: Yup.string(),
    gender: Yup.string(),
    level: Yup.string(),
    // Request Details
    dateOfExit: Yup.date()
      .required('Date of exit is required')
      .test('today-or-future', 'Date of exit must be today or a future date', value =>
        isTodayOrFutureDate(value)
      ),
    reasonOfExit: Yup.string().required('Reason for leaving is required'),
    otherReasonOfExit: Yup.string().test(
      'other-reason-required',
      'Please provide the other reason for leaving',
      function (value: string | undefined): boolean {
        const parent = this.parent as IClearanceFormValues;
        return parent.reasonOfExit !== 'Other' || Boolean(value?.trim());
      }
    ),
    remarks: Yup.string().max(500, 'Remarks cannot exceed 500 characters'),
    // Approvers Details
    lineManagerApprover: Yup.string().required('Line manager approver is required'),
    staffShopApprover: Yup.string().required('Fleet approver is required'),
    saccoApprover: Yup.string(),
    facilitiesApprover: Yup.string(),
    clinicApprover: Yup.string(),
    financeApprover: Yup.string(),
    securityApprover: Yup.string(),
    hrBusinessPartnerApprover: Yup.string(),
    dbsApprover: Yup.string(),
  }) as ReturnType<typeof Yup.object>;

export type FormMode = 'create' | 'view';

export interface INewRequestFormProps {
  /** Form mode - 'create' for new request, 'view' for viewing existing */
  mode?: FormMode;
  /** Initial values to pre-fill the form (used in view mode or for editing) */
  initialData?: Partial<IClearanceFormValues>;
  /** Current logged-in user's display name, used to preselect self requests */
  currentUserName?: string;
  /** Current logged-in user's email, used to preselect self requests */
  currentUserEmail?: string;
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
  const fieldStyles = useStyles();
  const showError = touched && error;

  return (
    <div className={fieldStyles.selectWrapper}>
      <label htmlFor={name} className={fieldStyles.label}>
        {label}
        {required && <span className={fieldStyles.requiredStar}>*</span>}
      </label>
      <select
        id={name}
        name={name}
        value={value}
        onChange={e => onChange(e.target.value)}
        onBlur={onBlur}
        disabled={readOnly}
        className={`${fieldStyles.select} ${readOnly ? fieldStyles.selectReadOnly : ''} ${showError ? fieldStyles.selectError : ''}`}
      >
        <option value="">{placeholder}</option>
        {options.map(opt => (
          <option key={opt.value} value={opt.value}>
            {opt.label}
          </option>
        ))}
      </select>
      {showError && <span className={fieldStyles.errorMessage}>{error}</span>}
    </div>
  );
};

// Helper to get initials from a name
const getInitials = (name: string): string => {
  const parts = name.trim().split(/\s+/);
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  return name.substring(0, 2).toUpperCase();
};

export const NewRequestForm: React.FC<INewRequestFormProps> = ({
  mode = 'create',
  initialData,
  currentUserName,
  currentUserEmail,
  onSubmit,
  onCancel,
}) => {
  const styles = useStyles();
  const isViewMode = mode === 'view';

  // State for dropdown data from SharePoint
  const [businessUnits, setBusinessUnits] = React.useState<IBusinessUnit[]>([]);
  const [departments, setDepartments] = React.useState<IDepartment[]>([]);
  const [locations, setLocations] = React.useState<ILocation[]>([]);
  const [levels, setLevels] = React.useState<ILevel[]>([]);
  const [approvers, setApprovers] = React.useState<IApprover[]>([]);
  const [isLoadingData, setIsLoadingData] = React.useState(true);
  const [loadError, setLoadError] = React.useState<string | undefined>(undefined);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [submitSuccess, setSubmitSuccess] = React.useState(false);

  // Self/other switch state
  const [isForSelf, setIsForSelf] = React.useState(true);

  // People picker state
  const [peopleSearchQuery, setPeopleSearchQuery] = React.useState('');
  const [peopleResults, setPeopleResults] = React.useState<IPersonResult[]>([]);
  const [isSearchingPeople, setIsSearchingPeople] = React.useState(false);
  const [showPeopleResults, setShowPeopleResults] = React.useState(false);
  const [selectedPerson, setSelectedPerson] = React.useState<IPersonResult | undefined>(undefined);
  const [selectedPersonImageUrl, setSelectedPersonImageUrl] = React.useState('');
  const searchTimeoutRef = React.useRef<ReturnType<typeof setTimeout> | undefined>(undefined);

  // Line Manager people picker state
  const [lineManagerSearchQuery, setLineManagerSearchQuery] = React.useState('');
  const [lineManagerResults, setLineManagerResults] = React.useState<IPersonResult[]>([]);
  const [isSearchingLineManager, setIsSearchingLineManager] = React.useState(false);
  const [showLineManagerResults, setShowLineManagerResults] = React.useState(false);
  const [selectedLineManager, setSelectedLineManager] = React.useState<IPersonResult | undefined>(
    undefined
  );
  const [selectedLineManagerImageUrl, setSelectedLineManagerImageUrl] = React.useState('');
  const lineManagerSearchTimeoutRef = React.useRef<ReturnType<typeof setTimeout> | undefined>(
    undefined
  );

  // Fetch dropdown data on mount
  React.useEffect(() => {
    const fetchData = async (): Promise<void> => {
      setIsLoadingData(true);
      setLoadError(undefined);

      try {
        const [businessUnitsData, departmentsData, locationsData, levelsData, approversData] =
          await Promise.all([
            getBusinessUnits(),
            getDepartments(),
            getLocations(),
            getLevels(),
            getApprovers(),
          ]);

        setBusinessUnits(businessUnitsData);
        setDepartments(departmentsData);
        setLocations(locationsData);
        setLevels(levelsData);
        setApprovers(approversData);
      } catch (error) {
        console.error('Error fetching form data:', error);
        setLoadError('Failed to load form data. Please try again.');
      } finally {
        setIsLoadingData(false);
      }
    };

    fetchData().catch(() => undefined);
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

  const locationOptions = locations.map(location => ({
    value: location.Title,
    label: location.Title,
  }));

  const levelOptions = levels.map(level => ({
    value: level.Title,
    label: level.Title,
  }));

  const reasonOfExitOptions = [
    { value: 'Termination', label: 'Termination' },
    { value: 'Resignation', label: 'Resignation' },
    { value: 'Other', label: 'Other' },
  ];

  // Normalize role text to avoid mismatches from accidental extra spaces/casing
  const normalizeRoleText = (value: string | undefined): string =>
    (value || '').trim().replace(/\s+/g, ' ').toLowerCase();

  // Group approvers by role for the dropdowns
  const getApproversByRole = (roleName: string): Array<{ value: string; label: string }> => {
    const normalizedRoleName = normalizeRoleText(roleName);
    return approvers
      .filter(approver => normalizeRoleText(approver.Role?.Title) === normalizedRoleName)
      .map(approver => ({
        value: approver.Title,
        label: `${approver.Title} (${approver.Email})`,
      }));
  };

  const normalizePersonName = (value: string | undefined): string =>
    (value || '').trim().replace(/\s+/g, ' ').toLowerCase();

  const findApproverEmailByName = (approverName: string): string => {
    const normalizedName = normalizePersonName(approverName);
    if (!normalizedName) return '';
    const match = approvers.find(a => normalizePersonName(a.Title) === normalizedName);
    return match?.Email || '';
  };

  // Merge default values with initial data
  const initialValues: IClearanceFormValues = {
    ...defaultFormValues,
    ...initialData,
  };

  // Formik hook
  const formik = useFormik<IClearanceFormValues>({
    initialValues,
    validationSchema: isViewMode ? undefined : createValidationSchema(isForSelf),
    enableReinitialize: true,
    onSubmit: async values => {
      if (!values.businessUnitId || !values.departmentId) {
        return;
      }

      setIsSubmitting(true);
      try {
        const selectedEmployeeEmail = selectedPerson?.email?.trim() || '';
        if (!selectedEmployeeEmail) {
          alert('Please select an employee from the people picker.');
          setIsSubmitting(false);
          return;
        }

        await createRequest({
          Title: values.name,
          Email: values.personalEmail,
          Business_x0020_UnitId: values.businessUnitId,
          Company_x0020_No: values.companyNo,
          DepartmentId: values.departmentId,
          Mobile_x0020_Number: values.mobileNumber,
          Job_x0020_Title: values.jobTitle,
          Address: values.address,
          POBOX: values.poBox,
          Country: values.country,
          Location: values.location,
          Gender: values.gender,
          Level: values.level,
          Date: values.dateOfExit,
          Reason_x0020_of_x0020_Exit:
            values.reasonOfExit === 'Other' ? values.otherReasonOfExit.trim() : values.reasonOfExit,
          Remarks: values.remarks,
          Line_x0020_Manager_x0020_Approve: values.lineManagerApprover,
          Line_x0020_Manager_x0020_Email:
            selectedLineManager?.email?.trim() ||
            findApproverEmailByName(values.lineManagerApprover),
          Staff_x0020_Shop_x0020_Approver: values.staffShopApprover,
          Sacco_x0020_Approver: values.saccoApprover,
          Facilities_x0020_Approver: values.facilitiesApprover,
          Clinic_x0020_Approver: values.clinicApprover,
          T_x0020__x0026__x0020_E_x0020_Ap: '',
          Finance_x0020_Approver: values.financeApprover,
          Security_x0020_Approver: values.securityApprover,
          HR_x0020_Business_x0020_Partner_: values.hrBusinessPartnerApprover,
          DBS_x0020_Approver: values.dbsApprover,
          Employee_x0020_Email: selectedEmployeeEmail,
          Staff_x0020_Shop_x0020_Email: findApproverEmailByName(values.staffShopApprover),
          Sacco_x0020_Email: findApproverEmailByName(values.saccoApprover),
          Facilities_x0020_Email: findApproverEmailByName(values.facilitiesApprover),
          Clinic_x0020_Email: findApproverEmailByName(values.clinicApprover),
          T_x0026_E_x0020_Email: '',
          Finance_x0020_Email: findApproverEmailByName(values.financeApprover),
          Security_x0020_Email: findApproverEmailByName(values.securityApprover),
          HR_x0020_Email: findApproverEmailByName(values.hrBusinessPartnerApprover),
          DBS_x0020_Email: findApproverEmailByName(values.dbsApprover),
          Status: 'Pending',
        });

        console.log('Request created successfully');
        setSubmitSuccess(true);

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

  // When switching request target, clear personal email to avoid implicit prefills.
  React.useEffect(() => {
    formik.setFieldValue('personalEmail', '').catch(() => undefined);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isForSelf]);

  React.useEffect(() => {
    if (isViewMode) return;

    if (!isForSelf) {
      setSelectedPerson(undefined);
      setSelectedPersonImageUrl('');
      setPeopleSearchQuery('');
      setPeopleResults([]);
      setShowPeopleResults(false);
      formik.setFieldValue('name', '').catch(() => undefined);
      return;
    }

    const selfName = (currentUserName || initialData?.name || '').trim();
    const selfEmail = (currentUserEmail || '').trim();
    if (!selfName && !selfEmail) return;

    const selfPerson: IPersonResult = {
      name: selfName || selfEmail,
      email: selfEmail,
      loginName: selfEmail,
      imageUrl: '',
    };

    setSelectedPerson(selfPerson);
    setSelectedPersonImageUrl('');
    setPeopleSearchQuery('');
    setPeopleResults([]);
    setShowPeopleResults(false);
    formik.setFieldValue('name', selfPerson.name).catch(() => undefined);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isForSelf, isViewMode, currentUserName, currentUserEmail, initialData?.name]);

  // People picker search handler with debounce
  const handlePeopleSearch = (query: string): void => {
    setPeopleSearchQuery(query);
    if (searchTimeoutRef.current) {
      clearTimeout(searchTimeoutRef.current);
    }
    if (query.trim().length < 2) {
      setPeopleResults([]);
      setShowPeopleResults(false);
      return;
    }
    setIsSearchingPeople(true);
    setShowPeopleResults(true);
    searchTimeoutRef.current = setTimeout(() => {
      searchPeople(query)
        .then(results => {
          setPeopleResults(results);
          setIsSearchingPeople(false);
        })
        .catch(() => {
          setPeopleResults([]);
          setIsSearchingPeople(false);
        });
    }, 300);
  };

  // Handle selecting a person from the picker
  const handlePersonSelect = (person: IPersonResult): void => {
    setSelectedPerson(person);
    setSelectedPersonImageUrl(person.imageUrl);
    formik.setFieldValue('name', person.name).catch(() => undefined);
    formik.setFieldValue('personalEmail', '').catch(() => undefined);
    setPeopleSearchQuery('');
    setPeopleResults([]);
    setShowPeopleResults(false);
  };

  // Handle clearing the selected person
  const handleClearPerson = (): void => {
    setSelectedPerson(undefined);
    setSelectedPersonImageUrl('');
    formik.setFieldValue('name', '').catch(() => undefined);
    formik.setFieldValue('personalEmail', '').catch(() => undefined);
    setPeopleSearchQuery('');
  };

  // Line manager people picker search handler with debounce
  const handleLineManagerSearch = (query: string): void => {
    setLineManagerSearchQuery(query);
    if (lineManagerSearchTimeoutRef.current) {
      clearTimeout(lineManagerSearchTimeoutRef.current);
    }
    if (query.trim().length < 2) {
      setLineManagerResults([]);
      setShowLineManagerResults(false);
      return;
    }
    setIsSearchingLineManager(true);
    setShowLineManagerResults(true);
    lineManagerSearchTimeoutRef.current = setTimeout(() => {
      searchPeople(query)
        .then(results => {
          setLineManagerResults(results);
          setIsSearchingLineManager(false);
        })
        .catch(() => {
          setLineManagerResults([]);
          setIsSearchingLineManager(false);
        });
    }, 300);
  };

  const handleLineManagerSelect = (person: IPersonResult): void => {
    setSelectedLineManager(person);
    setSelectedLineManagerImageUrl(person.imageUrl);
    formik.setFieldValue('lineManagerApprover', person.name).catch(() => undefined);
    setLineManagerSearchQuery('');
    setLineManagerResults([]);
    setShowLineManagerResults(false);
  };

  const handleClearLineManager = (): void => {
    setSelectedLineManager(undefined);
    setSelectedLineManagerImageUrl('');
    formik.setFieldValue('lineManagerApprover', '').catch(() => undefined);
    setLineManagerSearchQuery('');
  };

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

  // Render the people picker for "other employee" mode
  const renderPeoplePicker = (): React.ReactNode => {
    if (selectedPerson) {
      return (
        <div className={styles.personPickerSelected}>
          {selectedPersonImageUrl ? (
            <img
              src={selectedPersonImageUrl}
              alt={selectedPerson.name}
              className={styles.personPickerSelectedAvatar}
            />
          ) : (
            <div className={styles.personPickerSelectedAvatarFallback}>
              {getInitials(selectedPerson.name)}
            </div>
          )}
          <div className={styles.personPickerSelectedInfo}>
            <span className={styles.personPickerSelectedName}>{selectedPerson.name}</span>
            <span className={styles.personPickerSelectedEmail}>{selectedPerson.email}</span>
          </div>
          <DismissCircleRegular
            className={styles.personPickerRemoveBtn}
            onClick={handleClearPerson}
            role="button"
            tabIndex={0}
          />
        </div>
      );
    }

    return (
      <div className={styles.personPickerWrapper}>
        <div className={styles.personPickerInputWrapper}>
          <SearchRegular className={styles.personPickerSearchIcon} />
          <input
            className={styles.personPickerInput}
            type="text"
            value={peopleSearchQuery}
            onChange={e => handlePeopleSearch(e.target.value)}
            onFocus={() => {
              if (peopleResults.length > 0) setShowPeopleResults(true);
            }}
            onBlur={() => {
              setTimeout(() => setShowPeopleResults(false), 200);
            }}
            placeholder="Search for an employee by name or email..."
          />
          {isSearchingPeople && <Spinner size="tiny" />}
        </div>
        {showPeopleResults && (
          <div className={styles.personPickerResults}>
            {peopleResults.length === 0 ? (
              <div className={styles.personPickerNoResults}>
                {isSearchingPeople
                  ? 'Searching...'
                  : peopleSearchQuery.length >= 2
                    ? 'No people found'
                    : 'Type at least 2 characters to search'}
              </div>
            ) : (
              peopleResults.map((person, idx) => (
                <div
                  key={`${person.email}-${idx}`}
                  className={styles.personPickerItem}
                  onClick={() => handlePersonSelect(person)}
                  role="button"
                  tabIndex={0}
                  onKeyDown={e => e.key === 'Enter' && handlePersonSelect(person)}
                >
                  {person.imageUrl ? (
                    <img
                      src={person.imageUrl}
                      alt={person.name}
                      className={styles.personPickerAvatar}
                    />
                  ) : (
                    <div className={styles.personPickerAvatarFallback}>
                      {getInitials(person.name)}
                    </div>
                  )}
                  <div className={styles.personPickerItemInfo}>
                    <span className={styles.personPickerItemName}>{person.name}</span>
                    <span className={styles.personPickerItemEmail}>{person.email}</span>
                  </div>
                </div>
              ))
            )}
          </div>
        )}
      </div>
    );
  };

  const renderLineManagerPeoplePicker = (): React.ReactNode => {
    if (selectedLineManager) {
      return (
        <div className={styles.personPickerSelected}>
          {selectedLineManagerImageUrl ? (
            <img
              src={selectedLineManagerImageUrl}
              alt={selectedLineManager.name}
              className={styles.personPickerSelectedAvatar}
            />
          ) : (
            <div className={styles.personPickerSelectedAvatarFallback}>
              {getInitials(selectedLineManager.name)}
            </div>
          )}
          <div className={styles.personPickerSelectedInfo}>
            <span className={styles.personPickerSelectedName}>{selectedLineManager.name}</span>
            <span className={styles.personPickerSelectedEmail}>{selectedLineManager.email}</span>
          </div>
          <DismissCircleRegular
            className={styles.personPickerRemoveBtn}
            onClick={handleClearLineManager}
            role="button"
            tabIndex={0}
          />
        </div>
      );
    }

    return (
      <div className={styles.personPickerWrapper}>
        <div className={styles.personPickerInputWrapper}>
          <SearchRegular className={styles.personPickerSearchIcon} />
          <input
            className={styles.personPickerInput}
            type="text"
            value={lineManagerSearchQuery}
            onChange={e => handleLineManagerSearch(e.target.value)}
            onFocus={() => {
              if (lineManagerResults.length > 0) setShowLineManagerResults(true);
            }}
            onBlur={() => {
              setTimeout(() => setShowLineManagerResults(false), 200);
            }}
            placeholder="Search line manager by name or email..."
          />
          {isSearchingLineManager && <Spinner size="tiny" />}
        </div>
        {showLineManagerResults && (
          <div className={styles.personPickerResults}>
            {lineManagerResults.length === 0 ? (
              <div className={styles.personPickerNoResults}>
                {isSearchingLineManager
                  ? 'Searching...'
                  : lineManagerSearchQuery.length >= 2
                    ? 'No people found'
                    : 'Type at least 2 characters to search'}
              </div>
            ) : (
              lineManagerResults.map((person, idx) => (
                <div
                  key={`${person.email}-${idx}`}
                  className={styles.personPickerItem}
                  onClick={() => handleLineManagerSelect(person)}
                  role="button"
                  tabIndex={0}
                  onKeyDown={e => e.key === 'Enter' && handleLineManagerSelect(person)}
                >
                  {person.imageUrl ? (
                    <img
                      src={person.imageUrl}
                      alt={person.name}
                      className={styles.personPickerAvatar}
                    />
                  ) : (
                    <div className={styles.personPickerAvatarFallback}>
                      {getInitials(person.name)}
                    </div>
                  )}
                  <div className={styles.personPickerItemInfo}>
                    <span className={styles.personPickerItemName}>{person.name}</span>
                    <span className={styles.personPickerItemEmail}>{person.email}</span>
                  </div>
                </div>
              ))
            )}
          </div>
        )}
      </div>
    );
  };

  return (
    <form className={styles.form} onSubmit={formik.handleSubmit}>
      {/* Self / Other Employee selection - first in create mode */}
      {!isViewMode && (
        <div className={styles.radioRow}>
          <Text className={styles.radioLabel}>Who is this request for?</Text>
          <RadioGroup
            layout="horizontal"
            value={isForSelf ? 'self' : 'other'}
            onChange={(_e, data) => setIsForSelf(data.value === 'self')}
          >
            <Radio value="self" label="Myself" />
            <Radio value="other" label="Another employee" />
          </RadioGroup>
        </div>
      )}

      {/* Employee Details Section */}
      <div className={styles.section}>
        <Text className={styles.sectionTitle}>Employee Details</Text>
        <div className={styles.formGrid}>
          {/* Employee Name - Always a People Picker in create mode */}
          {!isViewMode ? (
            <Field
              label="Employee"
              required
              validationState={!formik.values.name ? 'none' : 'success'}
              validationMessage={
                formik.touched.name && formik.errors.name ? formik.errors.name : undefined
              }
            >
              {renderPeoplePicker()}
            </Field>
          ) : (
            <Field
              label="Name"
              validationState={getFieldValidationState('name')}
              validationMessage={getFieldError('name')}
            >
              <Input
                id="name"
                name="name"
                value={formik.values.name}
                readOnly
                className={styles.readOnlyField}
              />
            </Field>
          )}

          {/* Personal Email - always visible */}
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
              onChange={(_e, data) =>
                formik.setFieldValue('personalEmail', data.value).catch(() => undefined)
              }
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

          <Field label="Employee ID">
            <Input
              id="companyNo"
              name="companyNo"
              placeholder="Enter employee ID"
              value={formik.values.companyNo}
              onChange={(_e, data) =>
                formik.setFieldValue('companyNo', data.value).catch(() => undefined)
              }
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
              onChange={(_e, data) =>
                formik.setFieldValue('mobileNumber', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="Job title"
            validationState={getFieldValidationState('jobTitle')}
            validationMessage={getFieldError('jobTitle')}
          >
            <Input
              id="jobTitle"
              name="jobTitle"
              placeholder="Enter job title"
              value={formik.values.jobTitle}
              onChange={(_e, data) =>
                formik.setFieldValue('jobTitle', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="Address"
            validationState={getFieldValidationState('address')}
            validationMessage={getFieldError('address')}
          >
            <Input
              id="address"
              name="address"
              placeholder="Enter physical address"
              value={formik.values.address}
              onChange={(_e, data) =>
                formik.setFieldValue('address', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="P. O. Box"
            validationState={getFieldValidationState('poBox')}
            validationMessage={getFieldError('poBox')}
          >
            <Input
              id="poBox"
              name="poBox"
              placeholder="Enter P. O. Box"
              value={formik.values.poBox}
              onChange={(_e, data) =>
                formik.setFieldValue('poBox', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <Field
            label="Country"
            validationState={getFieldValidationState('country')}
            validationMessage={getFieldError('country')}
          >
            <Input
              id="country"
              name="country"
              placeholder="Enter Country"
              value={formik.values.country}
              onChange={(_e, data) =>
                formik.setFieldValue('country', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          <SelectField
            label="Location"
            name="location"
            value={formik.values.location}
            options={locationOptions}
            onChange={value => formik.setFieldValue('location', value).catch(() => undefined)}
            onBlur={() => formik.setFieldTouched('location', true)}
            placeholder="Select location"
            readOnly={isViewMode}
            error={formik.errors.location}
            touched={formik.touched.location}
          />

          <SelectField
            label="Gender"
            name="gender"
            value={formik.values.gender}
            options={[
              { value: 'Male', label: 'Male' },
              { value: 'Female', label: 'Female' },
            ]}
            onChange={value => formik.setFieldValue('gender', value).catch(() => undefined)}
            onBlur={() => formik.setFieldTouched('gender', true)}
            placeholder="Select gender"
            readOnly={isViewMode}
            error={formik.errors.gender}
            touched={formik.touched.gender}
          />

          <SelectField
            label="Level"
            name="level"
            value={formik.values.level}
            options={levelOptions}
            onChange={value => formik.setFieldValue('level', value).catch(() => undefined)}
            onBlur={() => formik.setFieldTouched('level', true)}
            placeholder="Select level"
            readOnly={isViewMode}
            error={formik.errors.level}
            touched={formik.touched.level}
          />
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
              min={isViewMode ? undefined : getLocalTodayDateString()}
              value={formik.values.dateOfExit}
              onChange={(_e, data) =>
                formik.setFieldValue('dateOfExit', data.value).catch(() => undefined)
              }
              onBlur={formik.handleBlur}
              readOnly={isViewMode}
              className={isViewMode ? styles.readOnlyField : undefined}
            />
          </Field>

          {isViewMode ? (
            <Field label="Reason for leaving">
              <Input
                id="reasonOfExit"
                name="reasonOfExit"
                value={formik.values.reasonOfExit}
                readOnly
                className={styles.readOnlyField}
              />
            </Field>
          ) : (
            <SelectField
              label="Reason for leaving"
              name="reasonOfExit"
              value={formik.values.reasonOfExit}
              options={reasonOfExitOptions}
              onChange={value => {
                formik.setFieldValue('reasonOfExit', value).catch(() => undefined);
                if (value !== 'Other') {
                  formik.setFieldValue('otherReasonOfExit', '').catch(() => undefined);
                }
              }}
              onBlur={() => formik.setFieldTouched('reasonOfExit', true)}
              placeholder="Select reason for leaving"
              required
              error={formik.errors.reasonOfExit}
              touched={formik.touched.reasonOfExit}
            />
          )}

          {!isViewMode && formik.values.reasonOfExit === 'Other' && (
            <Field
              label="Other reason"
              required
              validationState={getFieldValidationState('otherReasonOfExit')}
              validationMessage={getFieldError('otherReasonOfExit')}
            >
              <Input
                id="otherReasonOfExit"
                name="otherReasonOfExit"
                placeholder="Enter reason for leaving"
                value={formik.values.otherReasonOfExit}
                onChange={(_e, data) =>
                  formik.setFieldValue('otherReasonOfExit', data.value).catch(() => undefined)
                }
                onBlur={formik.handleBlur}
              />
            </Field>
          )}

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
              onChange={(_e, data) =>
                formik.setFieldValue('remarks', data.value).catch(() => undefined)
              }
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
            {isViewMode ? (
              <Input
                id="lineManagerApprover"
                name="lineManagerApprover"
                value={formik.values.lineManagerApprover}
                readOnly
                className={styles.readOnlyField}
              />
            ) : (
              renderLineManagerPeoplePicker()
            )}
          </Field>

          <SelectField
            label="Fleet Approver"
            name="staffShopApprover"
            value={formik.values.staffShopApprover}
            options={getApproversByRole('Fleet Approver')}
            onChange={value => formik.setFieldValue('staffShopApprover', value)}
            placeholder="Select approver"
            required={!isViewMode}
            readOnly={isViewMode}
            error={formik.errors.staffShopApprover}
            touched={formik.touched.staffShopApprover}
          />

          <SelectField
            label="Saccos Approver"
            name="saccoApprover"
            value={formik.values.saccoApprover}
            options={getApproversByRole('Saccos Approver')}
            onChange={value => formik.setFieldValue('saccoApprover', value)}
            placeholder="Select approver"
            readOnly={isViewMode}
          />

          <SelectField
            label="Health & Safety Approver"
            name="clinicApprover"
            value={formik.values.clinicApprover}
            options={getApproversByRole('Health & Safety Approver')}
            onChange={value => formik.setFieldValue('clinicApprover', value)}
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
            label="HR Approver"
            name="hrBusinessPartnerApprover"
            value={formik.values.hrBusinessPartnerApprover}
            options={getApproversByRole('HR Approver')}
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
              onClick={() => {
                formik.resetForm();
                setSelectedPerson(undefined);
                setSelectedPersonImageUrl('');
                setPeopleSearchQuery('');
                setSelectedLineManager(undefined);
                setSelectedLineManagerImageUrl('');
                setLineManagerSearchQuery('');
              }}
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
