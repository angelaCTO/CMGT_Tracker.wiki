OBJECTIVE: 

Processes all BP CRs 1-4 sheets by first iterating through records. Once a unique CR_ID has been found, ensure that it is of WR_Type key = 'Solution', else backtrack, remove all 'Non-Solutions' that have matching CR_IDs, then remove duplicate records by CR_ID criteria

NOTES:

Optimization Attempt - Disable all automatic application events until all sheets have been processed. Counts will update automatically upon completion. Once script has completed, application settings will to its original state

Naming - "Name" may not be the same as its "CodeName" which is immutable (this is best) as future revisions will not affect sheet coding. The following naming correspondence
    "1st BP CRs" = Sheet5
    "2nd BP CRs" = Sheet8
    "3rd BP CRs" = Sheet111
    "4th BP CRs" = Sheet14