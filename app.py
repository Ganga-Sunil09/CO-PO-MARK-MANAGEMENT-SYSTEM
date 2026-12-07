
                            updates = []
                            validation_errors = []

                            for row_number, row in edited_df.iterrows():

                                try:

                                    obtained = float(row["Obtained Mark"])
                                    maximum = float(row["Maximum Mark"])

                                except (ValueError, TypeError):

                                    validation_errors.append(
                                        f"Invalid marks in row {row_number}."
                                    )

                                    continue

                                if (
                                    pd.isna(obtained)
                                    or pd.isna(maximum)
                                    or obtained < 0
                                    or maximum <= 0
                                    or obtained > maximum
                                ):

                                    validation_errors.append(
                                        f"Check marks for Admission No "
                                        f"{row['Admission No']}."
                                    )

                                    continue

                                original = original_records.get(
                                    int(row_number)
                                )

                                if original is None:

                                    validation_errors.append(
                                        f"Original record not found for row "
                                        f"{row_number}."
                                    )

                                    continue

                                if (
                                    obtained != float(original["Obtained Mark"])
                                    or maximum != float(original["Maximum Mark"])
                                ):

                                    updates.append({

                                        "rowNumber": int(row_number),

                                        "expected": original["expected"],

                                        "obtained": obtained,

                                        "maximum": maximum
                                    })

                            if validation_errors:

                                for error in validation_errors:
                                    st.error(error)

                            elif not updates:

                                st.info("No changes were made.")

                            else:

                                with st.spinner(
                                    "Saving changes to Google Sheets..."
                                ):

                                    success, message = (
                                        update_course_assessments(updates)
                                    )

                                if success:

                                    st.success(message)

                                    st.session_state.pop(records_key, None)
                                    st.session_state.pop(edit_mode_key, None)

                                    st.rerun()

                                else:

                                    st.error(message)

                    with cancel_col:

                        if st.button(
                            "Cancel",
                            key=f"cancel_assessment_edit_{course_context}"
                        ):

                            st.session_state[edit_mode_key] = False
                            st.rerun()


# =========================================================
# FOOTER
# =========================================================

st.markdown(
    """
    <div class="app-footer">
        Developed by MIMAMSA | Department of Statistics
    </div>
    """,
    unsafe_allow_html=True
)
