import React, { FC, useEffect, useState } from 'react'
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DialogTrigger,
  MessageBar,
  MessageBarBody,
  Spinner
} from '@fluentui/react-components'
import { Dismiss24Regular } from '@fluentui/react-icons'
import strings from 'AnnouncementStrings'
import styles from './CreateAnnouncementDialog.module.scss'
import { IAnnouncement, IListField } from '../types'
import { Severity } from '../../model'
import { AnnouncementListService } from '../../services/AnnouncementListService'
import { useCreateAnnouncementForm } from './useCreateAnnouncementForm'
import { FieldInput } from './FieldInput'
import { SHOW_AS_BANNER_FIELD } from '../../constants'
import { getPublishSummary, INotificationRecipients } from '../../util/publishSummary'

export interface ICreateAnnouncementDialogProps {
  open: boolean
  /**
   * All list fields; the form shows the editable ones
   */
  fields: IListField[]
  /**
   * Fields hidden from the form in the web part properties (`false` = hidden)
   */
  hiddenFormFields?: Record<string, boolean>
  /**
   * Levels the notification add-on always notifies about: «Varsle i Teams» is
   * selected and locked for them
   */
  alwaysNotified?: Severity[]
  service: AnnouncementListService
  onOpenChange: (open: boolean) => void
  /**
   * The announcement to edit. Without it the form registers a new one.
   */
  announcement?: IAnnouncement
  /**
   * Called after the announcement has been created or updated
   */
  onSaved: () => void
}

/**
 * Width of the dialog with two columns (Fluent's dialogs are 600px)
 */
const FORM_MAX_WIDTH = 960

/**
 * Whether a field holds what the announcement says (title and text fields).
 * They go in the left column of the form; the rest is metadata, to the right.
 */
function isContentField(field: IListField): boolean {
  return field.type === 'Text' || field.type === 'Note'
}

/**
 * Dialog for registering a new announcement, or editing an existing one. The
 * form is built from the fields of the announcement list.
 */
export const CreateAnnouncementDialog: FC<ICreateAnnouncementDialogProps> = (props) => {
  const { formFields, values, lockedFields, errors, saving, saveError, setValue, submit } =
    useCreateAnnouncementForm(
      props.open,
      props.fields,
      props.hiddenFormFields,
      props.alwaysNotified ?? [],
      props.service,
      props.onSaved,
      props.announcement
    )

  // Who the notification add-on notifies, for the summary of a new announcement
  const [recipients, setRecipients] = useState<INotificationRecipients | null>(null)
  useEffect(() => {
    if (!props.open || props.announcement) return
    let current = true
    props.service
      .getNotificationRecipients()
      .then((result) => current && setRecipients(result))
      .catch(() => undefined)
    return () => {
      current = false
    }
  }, [props.open, props.announcement, props.service])

  /**
   * What happens when a new announcement is saved, so that no one posts a test
   * to everyone by mistake
   */
  const summary = props.announcement
    ? null
    : getPublishSummary({
        values,
        hasBannerField: formFields.some((field) => field.internalName === SHOW_AS_BANNER_FIELD),
        alwaysNotified: props.alwaysNotified ?? [],
        recipients
      })

  const searchPeople = (query: string, allowGroups: boolean) =>
    props.service.searchPeople(query, allowGroups)

  const renderField = (field: IListField) => (
    <FieldInput
      key={field.internalName}
      field={field}
      value={values[field.internalName]}
      error={errors[field.internalName]}
      disabled={saving || field.internalName in lockedFields}
      hint={lockedFields[field.internalName]}
      onChange={(value) => setValue(field.internalName, value)}
      searchPeople={searchPeople}
    />
  )

  // Two columns on wide screens: what the announcement says to the left, and
  // the settings (level, status, dates, people, switches) to the right
  const contentFields = formFields.filter(isContentField)
  const metadataFields = formFields.filter((field) => !isContentField(field))
  const twoColumns = contentFields.length > 0 && metadataFields.length > 0

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface
        aria-describedby={undefined}
        style={twoColumns ? { maxWidth: FORM_MAX_WIDTH } : undefined}>
        <form
          onSubmit={(event) => {
            event.preventDefault()
            submit().catch(() => {
              // Errors are shown in the form
            })
          }}>
          <DialogBody>
            <DialogTitle
              action={
                <DialogTrigger action='close'>
                  <Button
                    appearance='subtle'
                    aria-label={strings.Aria.CloseDialog}
                    icon={<Dismiss24Regular />}
                    disabled={saving}
                  />
                </DialogTrigger>
              }>
              {props.announcement ? strings.EditDialogTitle : strings.CreateDialogTitle}
            </DialogTitle>
            <DialogContent className={twoColumns ? styles.form : styles.formSingle}>
              {twoColumns ? (
                <>
                  <div className={styles.column}>{contentFields.map(renderField)}</div>
                  <div className={styles.column}>{metadataFields.map(renderField)}</div>
                </>
              ) : (
                formFields.map(renderField)
              )}
              {summary && (
                // Multiline, so a long text wraps instead of widening the form
                <MessageBar
                  intent={summary.notifies ? 'warning' : 'info'}
                  layout='multiline'
                  className={styles.summary}>
                  <MessageBarBody>{summary.text}</MessageBarBody>
                </MessageBar>
              )}
              {saveError && (
                <MessageBar intent='error' layout='multiline' className={styles.saveError}>
                  <MessageBarBody>{saveError}</MessageBarBody>
                </MessageBar>
              )}
            </DialogContent>
            <DialogActions>
              <DialogTrigger disableButtonEnhancement>
                <Button appearance='secondary' disabled={saving}>
                  {strings.CancelButtonText}
                </Button>
              </DialogTrigger>
              <Button
                type='submit'
                appearance='primary'
                disabled={saving}
                icon={saving ? <Spinner size='tiny' /> : undefined}>
                {summary?.notifies ? strings.SaveAndNotifyButtonText : strings.SaveButtonText}
              </Button>
            </DialogActions>
          </DialogBody>
        </form>
      </DialogSurface>
    </Dialog>
  )
}
