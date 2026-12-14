import * as React from 'react';
import { DefaultButton, Dialog, DialogType, DialogFooter, PrimaryButton, Dropdown, IDropdownOption, Spinner, SpinnerSize, MessageBar, MessageBarType } from '@fluentui/react';
import { SPHttpClient } from '@microsoft/sp-http';
import { VacancyStatusService, IVacancyStatusChoice } from '../services/VacancyStatusService';

export interface IUpdateVacancyStatusButtonProps {
  vacancyId: number;
  spHttpClient: SPHttpClient;
  siteUrl: string;
  buttonText?: string;
  onStatusUpdated?: () => void;
  disabled?: boolean;
}

export const UpdateVacancyStatusButton: React.FC<IUpdateVacancyStatusButtonProps> = (props) => {
  const { vacancyId, spHttpClient, siteUrl, buttonText, onStatusUpdated, disabled } = props;

  const [isDialogOpen, setIsDialogOpen] = React.useState<boolean>(false);
  const [loading, setLoading] = React.useState<boolean>(false);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [success, setSuccess] = React.useState<string>('');
  const [statusChoices, setStatusChoices] = React.useState<IVacancyStatusChoice[]>([]);
  const [selectedStatusId, setSelectedStatusId] = React.useState<string>('');

  const service = React.useMemo(
    () => new VacancyStatusService(spHttpClient, siteUrl),
    [spHttpClient, siteUrl]
  );

  const loadStatusData = React.useCallback(async (): Promise<void> => {
    setLoading(true);
    setError('');

    try {
      const [choices, currentStatusId] = await Promise.all([
        service.getVacancyStatusChoices(),
        service.getCurrentVacancyStatus(vacancyId)
      ]);

      setStatusChoices(choices);
      setSelectedStatusId(currentStatusId ? String(currentStatusId) : (choices.length > 0 ? choices[0].value : ''));
    } catch (err: any) {
      setError(err?.message || 'Failed to load status data');
      console.error('[UpdateVacancyStatusButton] Load error:', err);
    } finally {
      setLoading(false);
    }
  }, [service, vacancyId]);

  const handleOpenDialog = React.useCallback(async (): Promise<void> => {
    setIsDialogOpen(true);
    setError('');
    setSuccess('');
    await loadStatusData();
  }, [loadStatusData]);

  const handleCloseDialog = React.useCallback((): void => {
    setIsDialogOpen(false);
    setError('');
    setSuccess('');
  }, []);

  const handleSave = React.useCallback(async (): Promise<void> => {
    if (!selectedStatusId) {
      setError('Please select a status');
      return;
    }

    setSaving(true);
    setError('');
    setSuccess('');

    try {
      await service.updateVacancyStatus(vacancyId, parseInt(selectedStatusId, 10));
      setSuccess('Vacancy status updated successfully!');
      
      setTimeout(() => {
        handleCloseDialog();
        if (onStatusUpdated) {
          onStatusUpdated();
        }
      }, 1500);
    } catch (err: any) {
      setError(err?.message || 'Failed to update status');
      console.error('[UpdateVacancyStatusButton] Save error:', err);
    } finally {
      setSaving(false);
    }
  }, [selectedStatusId, service, vacancyId, handleCloseDialog, onStatusUpdated]);

  const dropdownOptions: IDropdownOption[] = statusChoices.map((choice) => ({
    key: choice.value,
    text: choice.label
  }));

  return (
    <>
      <DefaultButton
        text={buttonText || 'Update Status'}
        onClick={handleOpenDialog}
        disabled={disabled}
      />

      <Dialog
        hidden={!isDialogOpen}
        onDismiss={handleCloseDialog}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Update Vacancy Status',
          subText: `Update the status for Vacancy ID: ${vacancyId}`
        }}
        modalProps={{
          isBlocking: saving,
          styles: { main: { maxWidth: 500 } }
        }}
      >
        {loading ? (
          <Spinner size={SpinnerSize.large} label="Loading status options..." />
        ) : (
          <>
            {error ? (
              <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>
                {error}
              </MessageBar>
            ) : null}

            {success ? (
              <MessageBar messageBarType={MessageBarType.success}>
                {success}
              </MessageBar>
            ) : null}

            <Dropdown
              label="Vacancy Status"
              placeholder="Select a status"
              options={dropdownOptions}
              selectedKey={selectedStatusId}
              onChange={(_, option) => setSelectedStatusId(option?.key as string)}
              disabled={saving}
              required
            />
          </>
        )}

        <DialogFooter>
          <PrimaryButton
            text="Save"
            onClick={handleSave}
            disabled={loading || saving || !selectedStatusId}
          />
          <DefaultButton
            text="Cancel"
            onClick={handleCloseDialog}
            disabled={saving}
          />
        </DialogFooter>
      </Dialog>
    </>
  );
};
